"""Rule family: lines the VBE cannot parse, as typing leaves them (XLIDE issue #234).

Ported from xlide_vscode/src/analyzer/diagnostics/rules/malformedLines.ts.
Measured in Excel 16.0 (build 20326, 2026-09-30) with a full compile.

- malformed-statement:
    `#asdf`, a directive that is not #If, #ElseIf, #Else, #End If or
    #Const -> "Syntax error" in a procedure and after one, "Expected: If
    or Else or ElseIf or End or EndIf or Const" above the first.
    `[asdf`, a bracket never closed -> "Syntax error", "Missing end
    bracket" in an Enum.
    `Sub` or `Function` with no name -> "Expected: identifier" above the
    first procedure, "Syntax error" after one.
    `Private Sub S(a b c)`, `S(x Property)`: a parameter followed by
    another word -> "Expected: list separator or )".
    An Enum line that is not `name [= value]`: `asdf qwer`, `.asdf` ->
    "Invalid inside Enum"; `asdf & qwer` -> "Expected: expression".
- reserved-keyword-in-expression: a statement keyword where a value
    goes: `Array(1, Const, 3)`, `Debug.Print RaiseEvent`, `Case Open`,
    `Dim a(Implements) As Long` -> "Syntax error"; `Const K = Dim` ->
    "Expected: expression".
- statement-outside-procedure: a lone `:` after a procedure -> "Only
    comments may appear after End Sub, End Function, or End Property". It
    compiles above the first procedure.
- malformed-statement, XLIDE issue #1321 (Excel 16.0, 2026-10-12): `Rem` on
    a directive line, which the VBE does not read as a comment there.
    `#If Win64 Then Rem note`, `#If True Rem note Then`, `#Else Rem note`
    and `#End If Rem note` are no directives at all: a later #Else has no
    #If, an #If is left open, and in a compiled arm the line is a "Syntax
    error". `#Const A = True Rem note` -> "Expected: end of statement",
    `#Const A = Rem note` -> "Expected: expression", `#Const Rem = 1` ->
    "Expected: identifier". So is a reserved word as the name, as
    `#Const Empty = 1`, `#Const Debug = 1` or `#Const String = 1`, while
    `#Const Error = 1` and `#Const Win64 = 1` compile: the words are
    is_reserved_identifier's, all 30 measured.

None of it is judged in an inactive #If branch, which the VBE does not
parse.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Literal, Protocol

from ...conditional import ConditionalActivityTracker
from ...js_compat import js_trim
from ...lexer.keyword_table import is_reserved_identifier
from ...lexer.token_helpers import (
    colon_directive_starts,
    directive_rem,
    first_token_at_or_after,
    is_decimal_line_number,
    misplaced_directive_starts,
    rem_directive_starts,
)
from ...lexer.token_kinds import TokenKind, VbaToken
from ...lexer.tokenize import tokenize_cached
from ...parser.nodes import EnumNode, ModuleNode, ProcedureNode, Span, VariableGroupNode
from ...parser.parser_state import is_then_or_else_keyword_at
from ..context import PushFn
from ..drawing_forms import drawing_forms
from ..walker import (
    active_module_members,
    bare_assignment_target,
    for_each_statement,
    for_each_variable_group,
    match_paren_from,
    statement_tokens,
    token_text,
)

_DIRECTIVE_WORDS = frozenset({"if", "elseif", "else", "end", "endif", "const"})

# Statement keywords that can never stand where a value goes. `To`, `Is`,
# `Else`, `As` and `New` are left out: each has a place inside a value's
# statement (`Case 1 To 3`, `Case Is > 1`, `Case Else`, `Set x = New C`).
_STATEMENT_KEYWORDS = frozenset(
    {
        "const", "raiseevent", "open", "close", "implements", "dim", "redim", "static", "sub",
        "function", "declare", "enum", "event", "option", "call", "goto", "gosub", "exit",
        "resume", "do", "loop", "wend", "while", "until", "with", "select", "case", "next", "for",
        "each", "then", "elseif", "if", "end", "public", "private", "friend", "global", "let",
        "set", "stop", "return", "lock", "unlock", "preserve", "withevents", "type", "put", "get",
        "kill", "step",
    }
)  # fmt: skip

_PARAMETER_MODIFIERS = frozenset({"optional", "byval", "byref", "paramarray"})


def _is_member_name(words: Sequence[VbaToken], k: int) -> bool:
    """True for a member's name, `o.To`, `o!In`: the word after a `.`, or after a `!` touching it."""
    previous = _at(words, k - 1)
    return previous is not None and (
        previous.raw_text == "." or (previous.raw_text == "!" and previous.end == words[k].start)
    )


# The operators `Case Is` takes before its value.
_CASE_IS_OPERATORS = frozenset({"=", "<>", "<", ">", "<=", ">="})

_TYPE_CHARACTER_RE = re.compile(r"^[$%&!#@]$")
_PARAM_TYPE_CHARACTER_RE = re.compile(r"^[$%&!#@^]$")

_Place = Literal["procedure", "top", "after"]


class _HasSpan(Protocol):
    @property
    def span(self) -> Span: ...


def check_malformed_lines(
    source: str,
    mod: ModuleNode,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
) -> None:
    procedures = [m for m in mod.members if isinstance(m, ProcedureNode)]
    named_procedures = [p for p in procedures if p.name != ""]
    first_named = named_procedures[0] if named_procedures else None

    def place(offset: int) -> _Place:
        if _inside_member(named_procedures, offset):
            return "procedure"
        return "top" if first_named is None or offset < first_named.span.start else "after"

    enums = [m for m in mod.members if isinstance(m, EnumNode)]

    def in_enum(offset: int) -> bool:
        return _inside_member(enums, offset)

    def active(span: Span) -> bool:
        return not (activity is not None and activity.is_inactive(span))

    toks = tokenize_cached(source)
    misplaced = misplaced_directive_starts(source)
    colon_lines = colon_directive_starts(source) if len(misplaced) > 0 else misplaced

    for i, tok in enumerate(toks):
        span = Span(tok.start, tok.end)
        if tok.start in misplaced:
            # After a directive's colon the line is directive-trailing-statement's.
            if active(span) and _logical_line_start(toks, i) not in colon_lines:
                where = "a line number" if tok.kind is TokenKind.OPERATOR else "a ':'"
                error = (
                    "Expected: line number or label or statement or end of statement"
                    if place(tok.start) == "top"
                    else "Syntax error"
                )
                push(
                    "malformedStatement",
                    f"A compiler directive must start its line: after {where} the VBE reads no "
                    f"#{toks[i + 1].raw_text} here, so it opens, divides, closes and defines "
                    f"nothing. This is a VBE compile error: {error}.",
                    Span(tok.start, toks[i + 1].end),
                )
            continue
        if tok.kind is TokenKind.DIRECTIVE and active(span):
            following = toks[i + 1] if i + 1 < len(toks) else None
            word = (
                following
                if following is not None and following.kind is not TokenKind.NEWLINE
                else None
            )
            if word is None or token_text(word) not in _DIRECTIVE_WORDS:
                error = (
                    "Expected: If or Else or ElseIf or End or EndIf or Const"
                    if place(tok.start) == "top"
                    else "Syntax error"
                )
                shown = f"#{word.raw_text}" if word is not None else "#"
                push(
                    "malformedStatement",
                    f"'{shown}' is no compiler directive: only #If, #ElseIf, #Else, #End If and "
                    f"#Const are. This is a VBE compile error: {error}.",
                    Span(tok.start, word.end) if word is not None else span,
                )
            elif not _check_const_name(toks, i, push):
                _check_directive_rem(source, toks, i, push)
        elif (
            tok.kind is TokenKind.BRACKETED_IDENTIFIER
            and not tok.raw_text.endswith("]")
            and active(span)
        ):
            error = "Missing end bracket" if in_enum(tok.start) else "Syntax error"
            push(
                "malformedStatement",
                f"'{tok.raw_text}' opens a bracketed name that never closes. This is a VBE compile "
                f"error: {error}.",
                span,
            )
        elif (
            tok.kind is TokenKind.COLON
            and _line_holds_only_colons(toks, i)
            and place(tok.start) == "after"
            and active(span)
        ):
            push(
                "statementOutsideProcedure",
                "A ':' after a procedure separates nothing. This is a VBE compile error: Only "
                "comments may appear after End Sub, End Function, or End Property.",
                span,
            )

    _check_statement_forms(
        toks, lambda span: active(span) and place(span.start) == "procedure", push
    )

    for member in active_module_members(mod, activity):
        if isinstance(member, ProcedureNode):
            _check_procedure_header(toks, member, place, push)

            def visit_statement(stmt: _HasSpan) -> None:
                _check_value_keywords(source, stmt.span, "statement", push)
                _check_keyword_qualifiers(source, stmt.span, push)
                _check_value_words(source, stmt.span, push)

            for_each_statement(member.body, visit_statement, activity)

            def visit_group(group: VariableGroupNode) -> None:
                _check_declaration_keywords(source, group, push)

            for_each_variable_group(member.body, visit_group, activity)
        elif isinstance(member, VariableGroupNode):
            _check_declaration_keywords(source, member, push)
        elif isinstance(member, EnumNode):
            _check_enum_lines(source, member, activity, push)

    # A drawing method's special form the VBE refuses: `Me.Line (0, 0)`,
    # `Me.Circle 100, 50`, `.Line` in a With block (drawing_forms.py).
    for form in drawing_forms(source).values():
        if form.refused and active(form.statement) and place(form.statement.start) == "procedure":
            push("malformedStatement", form.refused, form.statement)


def _inside_member(members: Sequence[_HasSpan], offset: int) -> bool:
    """Members are source-ordered and non-overlapping; their boundary tokens are outside."""
    lo = 0
    hi = len(members)
    while lo < hi:
        mid = lo + (hi - lo) // 2
        if members[mid].span.start < offset:
            lo = mid + 1
        else:
            hi = mid
    return lo > 0 and offset < members[lo - 1].span.end


# The operators a VB.NET-style compound assignment puts before `=`: `x += 1`.
# The other operators are an operator run, invalid-expression-syntax's.
_COMPOUND_ASSIGNMENT_OPERATORS = frozenset({"+", "-"})


@dataclass(slots=True)
class _SelectState:
    saw_else: bool


def _at(toks: Sequence[VbaToken], i: int) -> VbaToken | None:
    """`toks[i]` as JavaScript reads it: undefined (None) outside the list."""
    return toks[i] if 0 <= i < len(toks) else None


def _raw_at(toks: Sequence[VbaToken], i: int) -> str | None:
    """`toks[i]?.rawText`."""
    tok = _at(toks, i)
    return tok.raw_text if tok is not None else None


def _check_statement_forms(
    toks: Sequence[VbaToken],
    in_procedure: Callable[[Span], bool],
    push: PushFn,
) -> None:
    """Statement forms the VBE refuses (XLIDE issue #369, measured in Excel 16.0):
    `Else If b Then` on its own line, `x += 1`, `Exit While`,
    `Call Debug.Print(...)` and any Call of Debug, a Case after Case Else, a
    Loop with a condition after a Do with one, a Loop with both While and
    Until, and `Case Is` with To or Like. Each statement of each line is read
    in order; `in_procedure` says whether a span is active code inside a
    procedure."""
    selects: list[_SelectState] = []
    dos: list[bool] = []

    def at(first: VbaToken, last: VbaToken) -> Span:
        return Span(first.start, last.end)

    def report(first: VbaToken, last: VbaToken, what: str, error: str) -> None:
        push("malformedStatement", f"{what} This is a VBE compile error: {error}.", at(first, last))

    def check_case_items(items: Sequence[VbaToken]) -> None:
        depth = 0
        start = 0
        for k in range(len(items) + 1):
            tok = _at(items, k)
            if tok is not None and tok.raw_text == "(":
                depth += 1
            elif tok is not None and tok.raw_text == ")":
                depth -= 1
            if tok is not None and (depth > 0 or tok.raw_text != ","):
                continue
            item = items[start:k]
            start = k + 1
            if token_text(_at(item, 0)) != "is":
                continue
            if token_text(_at(item, 1)) == "like":
                report(
                    item[0],
                    item[1],
                    "Case Is takes a comparison operator, and Like is none.",
                    "Syntax error",
                )
            else:
                to = next(
                    (t for k, t in enumerate(item) if token_text(t) == "to" and not _is_member_name(item, k)),
                    None,
                )
                if to is not None:
                    report(
                        item[0],
                        to,
                        "Case Is takes one value: a range with To is a Case of its own.",
                        "Syntax error",
                    )
                elif (
                    (
                        item[1].canonical_text
                        if len(item) > 1 and item[1].canonical_text is not None
                        else _raw_at(item, 1)
                    )
                    or ""
                ) not in _CASE_IS_OPERATORS:
                    second = _at(item, 1)
                    report(
                        item[0],
                        second if second is not None else item[0],
                        "Case Is takes a comparison operator before its value: Case Is > 5.",
                        "Syntax error",
                    )

    def check_condition(words: Sequence[VbaToken], at_index: int) -> None:
        """`Do While` or `Loop Until` at `words[at_index]` with no condition after it."""
        kind = token_text(_at(words, at_index))
        if (kind == "while" or kind == "until") and len(words) == at_index + 1:
            report(
                words[0],
                words[at_index],
                f"{words[0].raw_text} {words[at_index].raw_text} needs a condition.",
                "Syntax error",
            )

    def check_for_header(words: Sequence[VbaToken]) -> None:
        """A For or For Each header without one of its parts: `For n = 1`, `For Each v`."""
        last = words[-1]

        def find(word: str) -> int:
            depth = 0
            for k in range(1, len(words)):
                raw = words[k].raw_text
                if raw == "(":
                    depth += 1
                elif raw == ")":
                    depth -= 1
                elif (
                    depth == 0
                    and words[k].kind is TokenKind.KEYWORD
                    and not _is_member_name(words, k)
                    and token_text(words[k]) == word
                ):
                    return k
            return -1

        if token_text(_at(words, 1)) == "each":
            in_at = find("in")
            if in_at == 2:
                report(words[0], words[2], "For Each needs its loop variable before In: For Each v In c.", "Syntax error")
            elif in_at < 0:
                report(words[0], last, "For Each needs In and what it walks: For Each v In c.", "Syntax error")
            elif in_at == len(words) - 1:
                report(words[0], last, "For Each ... In needs the collection or array it walks.", "Syntax error")
            return
        to_at = find("to")
        step_at = find("step")
        if to_at < 0:
            report(words[0], last, "A For loop needs To and its end value: For n = 1 To 10.", "Syntax error")
        elif to_at == len(words) - 1:
            report(words[0], words[to_at], "For ... To needs the loop's end value.", "Syntax error")
        elif step_at == len(words) - 1:
            report(words[0], words[step_at], "Step needs a value: Step 2.", "Syntax error")

    def check_statement(words: Sequence[VbaToken]) -> None:
        head = token_text(words[0])
        for k in range(len(words) - 1):
            if token_text(words[k]) == "exit" and token_text(words[k + 1]) == "while":
                report(
                    words[k],
                    words[k + 1],
                    "'Exit While' is no statement: a While loop has no exit of its own, so use Do "
                    "While ... Loop and Exit Do.",
                    "Syntax error",
                )
            if (
                token_text(words[k]) == "call"
                and token_text(words[k + 1]) == "debug"
                and _raw_at(words, k + 2) == "."
                and _at(words, k + 3) is not None
            ):
                report(
                    words[k],
                    words[k + 3],
                    f"Call cannot run Debug.{words[k + 3].raw_text}: write it without Call.",
                    "Syntax error",
                )
        # `x += 1`: an operator glued to the assignment's `=`.
        if words[0].kind is TokenKind.IDENTIFIER:
            eq = next((k for k, tok in enumerate(words) if tok.raw_text == "="), -1)
            if eq > 1:
                op = words[eq - 1]
                if (
                    op.end == words[eq].start
                    and op.raw_text in _COMPOUND_ASSIGNMENT_OPERATORS
                    and all(
                        tok.raw_text == "." or tok.kind is TokenKind.IDENTIFIER
                        for tok in words[1 : eq - 1]
                    )
                ):
                    target = "".join(tok.raw_text for tok in words[0 : eq - 1])
                    report(
                        op,
                        words[eq],
                        f"'{op.raw_text}=' is no VBA operator: write {target} = {target} "
                        f"{op.raw_text} ...",
                        "Syntax error",
                    )
        if head == "select" and token_text(_at(words, 1)) == "case":
            selects.append(_SelectState(saw_else=False))
        elif head == "end" and token_text(_at(words, 1)) == "select":
            if selects:
                selects.pop()
        elif head == "case":
            select = selects[-1] if selects else None
            if token_text(_at(words, 1)) == "else":
                if select is not None:
                    select.saw_else = True
            else:
                if select is not None and select.saw_else:
                    report(
                        words[0],
                        words[-1],
                        "A Case after Case Else in the same Select Case can never run.",
                        "Case without Select Case",
                    )
                check_case_items(words[1:])
        elif head == "do":
            dos.append(
                len(words) > 1
                and (token_text(words[1]) == "while" or token_text(words[1]) == "until")
            )
            check_condition(words, 1)
        elif head == "loop":
            conditioned = dos.pop() if dos else None
            # A member named While or Until, `o.Until`, is no condition keyword.
            kinds = [
                tok
                for k, tok in enumerate(words)
                if k > 0
                and not _is_member_name(words, k)
                and (token_text(tok) == "while" or token_text(tok) == "until")
            ]
            if len(kinds) > 1:
                report(
                    kinds[0],
                    kinds[1],
                    "A Loop takes one condition, While or Until, not both.",
                    "Syntax error",
                )
            elif len(kinds) == 1 and conditioned:
                report(
                    words[0],
                    kinds[0],
                    "A Loop with a condition closes a Do with none; this Do has its own.",
                    "Loop without Do",
                )
            else:
                check_condition(words, 1)
        elif head == "while" and len(words) == 1:
            report(words[0], words[0], "While needs a condition: While n < 10.", "Syntax error")
        elif head == "for":
            check_for_header(words)

    line: list[VbaToken] = []

    def flush_line() -> None:
        nonlocal line
        words = [tok for tok in line if tok.kind is not TokenKind.COMMENT]
        line = []
        # Read statement by statement: `Sub Main(): Stop 1: End Sub` has
        # statements of the procedure on the line that declares it.
        _check_statement_shapes(words, lambda first, last: in_procedure(at(first, last)), report)
        if len(words) == 0 or not in_procedure(at(words[0], words[-1])):
            return
        # `Else If b Then` with nothing after Then: Else and a block If header.
        if (
            token_text(words[0]) == "else"
            and token_text(_at(words, 1)) == "if"
            and token_text(words[-1]) == "then"
        ):
            report(
                words[0],
                words[-1],
                "'Else If ... Then' starts a block If on the Else line; write ElseIf, one word.",
                "Syntax error",
            )
        for statement in _split_statements(words):
            check_statement(statement)

    for tok in toks:
        if tok.kind is TokenKind.NEWLINE:
            flush_line()
        else:
            line.append(tok)
    flush_line()


# What may follow `End` in a statement: the blocks End closes.
_END_BLOCK_WORDS = frozenset({"if", "sub", "function", "property", "select", "with", "type", "enum"})

_Report = Callable[[VbaToken, VbaToken, str, str], None]


def _check_statement_shapes(
    words: Sequence[VbaToken],
    in_procedure: Callable[[VbaToken, VbaToken], bool],
    report: _Report,
) -> None:
    """End, Stop, Error, On Error and On ... GoTo in a shape the VBE refuses, each
    a Syntax error (measured in Excel, Word, PowerPoint and Access 16.0, build
    20527):

    - `End 1`, `End n`, `End (1)`, and `If v Then End Else Beep`: nothing may
      follow End but the block it closes, not even a one-line If's Else.
    - `Stop 1`: Stop takes nothing, though a one-line If's Else may follow it.
    - `Error`, with no number, also before a one-line If's Else, and
      `Error 5, 6`. `Error: Beep` at the start of a line is the label Error.
    - `On Error GoTo` with no target, a negative one but -1 (`-2`, `-0`), or
      anything after its target (`On Error GoTo 0 1`).
    - `On Error Resume` followed by anything but Next, by nothing, or by
      anything after Next (`On Error Resume Next 1`).
      A reserved word after GoTo or Resume, a one-line If's Else among them,
      is the jump-target check's (control_flow.py), which reports it as a label.
    - `On n GoTo A, , B`: an empty place in the list, first, last or between.

    `words` is one line's tokens without comments. Its statements end at its
    colons, and from a one-line If on, also at each Then and Else, past any
    colon: in `If v Then Beep: Stop Else Beep`, Stop is a statement of its own.
    A block If's Else line starts its statement after the Else, and an ElseIf
    line with more after its Then is read as a one-line If is."""
    line_start = 1 if is_decimal_line_number(_at(words, 0)) else 0
    in_if = False
    from_ = line_start
    depth = 0
    for k in range(line_start, len(words) + 1):
        tok = _at(words, k)
        # A block If's Else line may carry a statement: `Else If n Then Stop`.
        if k == from_ and not in_if and is_then_or_else_keyword_at(words, k, "else"):
            from_ = k + 1
            continue
        # An If or ElseIf whose Then ends the line heads a block; with more
        # after its Then, its statements follow on this line.
        if (
            k == from_
            and not in_if
            and (token_text(tok) == "if" or token_text(tok) == "elseif")
            and not _ends_at_its_then(words, k)
        ):
            in_if = True
        if tok is not None and tok.raw_text == "(":
            depth += 1
        elif tok is not None and tok.raw_text == ")":
            depth -= 1
        colon = tok is not None and tok.kind is TokenKind.COLON
        branch = (
            tok is not None
            and in_if
            and depth == 0
            and (
                is_then_or_else_keyword_at(words, k, "then")
                or is_then_or_else_keyword_at(words, k, "else")
            )
        )
        if tok is not None and not colon and not branch:
            continue
        # A name and a colon at the line's start, past a line number, is a label.
        label = from_ == line_start and k == from_ + 1 and colon
        if not label and k > from_ and in_procedure(words[from_], words[k - 1]):
            _check_shape(words, from_, k, report)
        if colon:
            depth = 0
        from_ = k + 1


def _ends_at_its_then(words: Sequence[VbaToken], at_index: int) -> bool:
    """True when the If or ElseIf at `at_index` heads a block: its Then, outside
    parentheses, is the line's last word."""
    depth = 0
    for k in range(at_index + 1, len(words)):
        raw = words[k].raw_text
        if raw == "(":
            depth += 1
        elif raw == ")":
            depth -= 1
        elif depth == 0 and is_then_or_else_keyword_at(words, k, "then"):
            return k == len(words) - 1
    return False


def _check_shape(words: Sequence[VbaToken], from_: int, to: int, report: _Report) -> None:
    """Checks the statement `words[from_:to]`, which ends at a colon, a one-line
    If's Then or Else, or the line's end."""
    head = words[from_]
    if head.kind is not TokenKind.KEYWORD:
        return
    last = words[to - 1]
    word = token_text(head)
    if word == "end":
        # Not even the Else of a one-line If may follow End; a colon may.
        following = _at(words, from_ + 1)
        next_ = None if following is not None and following.kind is TokenKind.COLON else following
        if next_ is not None and token_text(next_) == "while":
            report(head, next_, "'End While' is no statement: a While loop ends at Wend.", "Syntax error")
        elif next_ is not None and token_text(next_) not in _END_BLOCK_WORDS:
            report(
                head,
                next_,
                f"'End' stops the program and takes nothing after it, so '{next_.raw_text}' cannot "
                "follow it.",
                "Syntax error",
            )
    elif word == "stop":
        if to > from_ + 1:
            report(head, last, "'Stop' takes no argument.", "Syntax error")
    elif word == "error":
        # `Error$ 5` compiles; this check leaves the function's spelling alone.
        following = _at(words, from_ + 1)
        if following is not None and following.raw_text == "$" and following.start == head.end:
            return
        if to == from_ + 1:
            report(head, head, "The Error statement needs an error number: Error 5.", "Syntax error")
        elif len(_top_level_commas(words, from_ + 1, to)) > 0:
            report(head, last, "The Error statement takes one error number.", "Syntax error")
    elif word == "on":
        _check_on_statement(words, from_, to, report)


def _check_on_statement(words: Sequence[VbaToken], from_: int, to: int, report: _Report) -> None:
    """`On [Local] Error GoTo|Resume ...` and `On n GoTo|GoSub a, b, ...`."""
    k = from_ + 1
    if token_text(_at(words, k)) == "local":
        k += 1
    last = words[to - 1]
    if token_text(_at(words, k)) == "error":
        verb = token_text(words[k + 1]) if k + 1 < to else None
        # `On Error Resume Stop`, and `Resume Else` in a one-line If: the
        # jump-target check (control_flow.py) reports the reserved word as a
        # label. Resume Next is the statement's own; GoTo Next is no target.
        after = _at(words, k + 2)
        resume_next = verb == "resume" and token_text(after) == "next"
        if (
            after is not None
            and after.kind is not TokenKind.INTEGER_LITERAL
            and is_reserved_identifier(after.raw_text)
            and not resume_next
        ):
            return
        if verb == "goto":
            # One label or line number, or -1 (a minus and 1, spaced or not).
            target = list(words[k + 2 : to])
            minus_one = (
                len(target) == 2
                and target[0].raw_text == "-"
                and target[1].kind is TokenKind.INTEGER_LITERAL
                and target[1].raw_text == "1"
            )
            if len(target) != 1 and not minus_one:
                report(
                    words[from_],
                    last,
                    "On Error GoTo takes one line label, line number, 0 or -1, and nothing after it.",
                    "Syntax error",
                )
        elif verb == "resume" and (k + 3 != to or token_text(_at(words, k + 2)) != "next"):
            report(
                words[from_],
                last,
                "On Error Resume takes only Next: On Error Resume Next, and nothing after it.",
                "Syntax error",
            )
        return
    depth = 0
    jump = -1
    for j in range(k, to):
        raw = words[j].raw_text
        if raw == "(":
            depth += 1
        elif raw == ")":
            depth -= 1
        elif depth == 0 and (token_text(words[j]) == "goto" or token_text(words[j]) == "gosub"):
            jump = j
            break
    if jump < 0:
        return
    start = jump + 1
    for comma in [*_top_level_commas(words, jump + 1, to), to]:
        if comma == start:
            report(
                words[jump],
                last,
                f"{words[jump].raw_text} needs a line label or line number in each place of its list.",
                "Syntax error",
            )
            return
        start = comma + 1


def _top_level_commas(words: Sequence[VbaToken], from_: int, to: int) -> list[int]:
    """The indices of the commas in `words[from_:to]` outside parentheses."""
    out: list[int] = []
    depth = 0
    for k in range(from_, to):
        raw = words[k].raw_text
        if raw == "(":
            depth += 1
        elif raw == ")":
            depth -= 1
        elif raw == "," and depth == 0:
            out.append(k)
    return out


def _split_statements(words: Sequence[VbaToken]) -> list[list[VbaToken]]:
    """A line's statements, split at top-level colons; a label's colon ends the label."""
    out: list[list[VbaToken]] = [[]]
    for tok in words:
        if tok.kind is TokenKind.COLON:
            out.append([])
        else:
            out[-1].append(tok)
    # A line number is no part of the statement after it: `10 For n = 1`.
    if is_decimal_line_number(_at(out[0], 0)):
        out[0].pop(0)
    return [statement for statement in out if len(statement) > 0]


def _line_holds_only_colons(toks: Sequence[VbaToken], index: int) -> bool:
    """True when the colon at `index` stands on a line with nothing else but colons and a comment."""
    j = index - 1
    while j >= 0 and toks[j].kind is not TokenKind.NEWLINE:
        if toks[j].kind is not TokenKind.COLON:
            return False
        j -= 1
    j = index + 1
    while j < len(toks) and toks[j].kind is not TokenKind.NEWLINE:
        if toks[j].kind is not TokenKind.COLON and toks[j].kind is not TokenKind.COMMENT:
            return False
        j += 1
    return True


def _check_procedure_header(
    toks: Sequence[VbaToken],
    proc: ProcedureNode,
    place: Callable[[int], _Place],
    push: PushFn,
) -> None:
    """`Sub` with no name, and a parameter followed by another word."""
    i = first_token_at_or_after(toks, proc.span.start)
    if i == len(toks):
        return
    header: list[VbaToken] = []
    while (
        i < len(toks)
        and toks[i].kind is not TokenKind.NEWLINE
        and toks[i].kind is not TokenKind.COMMENT
    ):
        header.append(toks[i])
        i += 1
    if proc.name == "":
        keyword = next(
            (tok for tok in header if token_text(tok) in ("sub", "function", "property")), None
        )
        if keyword is not None:
            error = "Expected: identifier" if place(proc.span.start) == "top" else "Syntax error"
            push(
                "malformedStatement",
                f"'{keyword.raw_text}' needs a name after it. This is a VBE compile error: "
                f"{error}.",
                Span(keyword.start, keyword.end),
            )
        return
    name_span = proc.name_span
    name_at = next(
        (
            k
            for k, tok in enumerate(header)
            if name_span is not None and tok.start == name_span.start
        ),
        -1,
    )
    open_ = name_at + 1 if name_at >= 0 and _raw_at(header, name_at + 1) == "(" else -1
    if open_ < 0:
        return
    close = match_paren_from(header, open_)
    if close < 0:
        return
    from_ = open_ + 1
    for k in range(open_ + 1, close + 1):
        if k < close and header[k].raw_text != ",":
            continue
        junk = _parameter_junk(header[from_:k])
        if junk is not None:
            push(
                "malformedStatement",
                f"'{junk.raw_text}' follows a parameter's name where only As, = or a comma can. "
                "This is a VBE compile error: Expected: list separator or ).",
                Span(junk.start, junk.end),
            )
            return
        from_ = k + 1


def _parameter_junk(param: Sequence[VbaToken]) -> VbaToken | None:
    """The token after a parameter's name that no parameter form allows there."""
    i = 0
    while i < len(param) and token_text(param[i]) in _PARAMETER_MODIFIERS:
        i += 1
    name = _at(param, i)
    if name is None:
        return None
    i += 1
    # A type character glued to the name, `s$` / `x^`, and an array's `()`.
    after = _at(param, i)
    if after is not None and after.start == name.end and _PARAM_TYPE_CHARACTER_RE.search(after.raw_text):
        i += 1
    if _raw_at(param, i) == "(" and _raw_at(param, i + 1) == ")":
        i += 2
    nxt = _at(param, i)
    if (
        nxt is None
        or nxt.kind is TokenKind.COMMENT
        or token_text(nxt) == "as"
        or nxt.raw_text == "="
    ):
        return None
    return nxt


def _find_print_statement_head(toks: Sequence[VbaToken], head: int) -> int:
    """Index of the `Print` token when a statement (or a single-line If's Then arm) is a Print statement."""

    def check_at(start: int) -> int:
        if start < len(toks) and token_text(toks[start]) == "print":
            return start
        if (
            start + 2 < len(toks)
            and toks[start + 1].raw_text == "."
            and token_text(toks[start + 2]) == "print"
        ):
            return start + 2
        return -1

    if token_text(_at(toks, head)) != "if":
        return check_at(head)
    depth = 0
    for i in range(head + 1, len(toks)):
        raw = toks[i].raw_text
        if raw == "(":
            depth += 1
        elif raw == ")":
            depth -= 1
        elif (
            depth == 0
            and token_text(toks[i]) == "then"
            and _raw_at(toks, i - 1) not in (".", "!")
        ):
            return check_at(i + 1)
    return -1


def _check_value_keywords(
    source: str, span: Span, context: Literal["statement", "const"], push: PushFn
) -> None:
    """A statement keyword where a value goes: inside parentheses, after an
    assignment's `=`, after Print, and after Case."""
    toks = statement_tokens(source, span)
    head = 1 if toks and is_decimal_line_number(toks[0]) else 0
    print_ = _find_print_statement_head(toks, head)
    if context == "const":
        value_from = 0
    elif token_text(_at(toks, 0)) == "case":
        value_from = 1
    elif print_ >= 0:
        value_from = print_ + 1
    else:
        value_from = _value_start(source, span, toks)
    depth = 0
    for i, tok in enumerate(toks):
        raw = tok.raw_text
        if raw == "(":
            depth += 1
            continue
        if raw == ")":
            depth -= 1
            continue
        # A one-line If's Else ends the Print list or the value before it, and a
        # statement follows: `If x Then Debug.Print 1 Else Set c = Nothing`
        # compiles (XLIDE #1729, measured in Excel, Word, PowerPoint and Access 16.0).
        if depth == 0 and i >= value_from >= 0 and tok.kind is TokenKind.KEYWORD and token_text(tok) == "else":
            return
        if tok.kind is not TokenKind.KEYWORD or token_text(tok) not in _STATEMENT_KEYWORDS:
            continue
        if depth == 0 and (value_from < 0 or i < value_from):
            continue
        # `.Open`, `!Close` and `Type:=1` name a member or an argument.
        prev = _raw_at(toks, i - 1)
        if prev == "." or prev == "!" or _raw_at(toks, i + 1) == ":=":
            continue
        error = "Expected: expression" if context == "const" else "Syntax error"
        push(
            "reservedKeywordInExpression",
            f"'{tok.raw_text}' is a statement keyword and cannot stand where a value goes. This "
            f"is a VBE compile error: {error}.",
            Span(span.start + tok.start, span.start + tok.end),
        )
        return


# Words with a statement's or a print list's meaning only, named where a value
# goes (XLIDE issue #318, measured in Excel 16.0): `TypeName(Tab)`, `Main = Print`,
# `1 + Shared` are a Syntax error, and so are `Tab(5)` and `Spc(5)` outside a
# Print list. Input, Len and Array take an argument list, and Seek
# needs its argument: bare, the first three are a Syntax error and
# Seek is "Argument not optional". So are LenB, Abs, Int, Fix, Sgn and the
# C-conversions below, after `=`, in a Print list and in an If's condition,
# `If Len Is Nothing Then` (XLIDE issue #1419, measured in Excel, Word,
# PowerPoint and Access 16.0).
VALUE_WORD_ERRORS: Mapping[str, str] = {
    "tab": "Syntax error",
    "spc": "Syntax error",
    "print": "Syntax error",
    "write": "Syntax error",
    "shared": "Syntax error",
    "input": "Syntax error",
    "len": "Syntax error",
    "array": "Syntax error",
    "seek": "Argument not optional",
    "lenb": "Syntax error",
    "abs": "Syntax error",
    "int": "Syntax error",
    "fix": "Syntax error",
    "sgn": "Syntax error",
    "cdbl": "Syntax error",
    "cstr": "Syntax error",
    "clng": "Syntax error",
    "cint": "Syntax error",
    "cbool": "Syntax error",
    "cvar": "Syntax error",
    "cdate": "Syntax error",
}

# The words of VALUE_WORD_ERRORS that are functions, fine with their argument list.
_ARGUMENT_LIST_WORDS = frozenset(
    word for word in VALUE_WORD_ERRORS if word not in ("tab", "spc", "print", "write", "shared")
)


def _check_value_words(source: str, span: Span, push: PushFn) -> None:
    toks = statement_tokens(source, span)
    head = 1 if toks and is_decimal_line_number(toks[0]) else 0
    is_if = token_text(_at(toks, head)) == "if"
    # A Print list, `Debug.Print "a"; Tab(5)` or `Print #1, Spc(2)`, takes Tab and Spc.
    print_ = _find_print_statement_head(toks, head)
    assigned = _value_start(source, span, toks)
    # After `=`; failing that, a Print list's items and an If's condition.
    condition = assigned < 0 and print_ < 0 and is_if
    value_from = assigned if assigned >= 0 else print_ + 1 if print_ >= 0 else head + 1 if condition else -1
    # The condition ends at Then; the arms are statements of their own.
    value_end = (
        next((k for k, tok in enumerate(toks) if token_text(tok) == "then"), -1) if condition else -1
    )
    # Open's `Len = 128` clause is the record length, in an If's arm too.
    open_ = next((k for k, tok in enumerate(toks) if token_text(tok) == "open"), -1)
    depth = 0
    for i, tok in enumerate(toks):
        depth += 1 if tok.raw_text == "(" else -1 if tok.raw_text == ")" else 0
        word = token_text(tok)
        if depth == 0 and i >= value_from >= 0 and tok.kind is TokenKind.KEYWORD and word == "else":
            return
        error = VALUE_WORD_ERRORS.get(word)
        nxt = _raw_at(toks, i + 1)
        if (
            not error
            or (depth == 0 and (value_from < 0 or i < value_from))
            or (value_end >= 0 and i >= value_end)
            or (_raw_at(toks, i - 1) or "") in (".", "!")
            or (nxt or "") in (".", "!", ":=")
        ):
            continue
        if (word == "tab" or word == "spc") and print_ >= 0 and i > print_:
            continue
        if word in _ARGUMENT_LIST_WORDS and (nxt == "(" or nxt == "$"):
            continue
        if word == "len" and 0 <= open_ < i:
            continue
        what = (
            "is a function that needs its file number"
            if word == "seek"
            else "belongs to a Print list"
            if word == "tab" or word == "spc"
            else "is a reserved word"
        )
        push(
            "argumentCount" if word == "seek" else "reservedKeywordInExpression",
            f"'{tok.raw_text}' {what} and cannot stand here as a value. This is a VBE compile "
            f"error: {error}.",
            Span(span.start + tok.start, span.start + tok.end),
        )
        return


# Words that cannot qualify a member: `Main = Print.Hi()` is a Syntax error
# whether or not a module of that name exists (XLIDE issue #247, measured in Excel
# 16.0). Get, Put, Open and Stop are statement keywords, reported above.
_NO_QUALIFIER_WORDS = frozenset(
    {"circle", "pset", "scale", "print", "input", "tab", "spc", "array", "lbound", "date"}
)


def _check_keyword_qualifiers(source: str, span: Span, push: PushFn) -> None:
    toks = statement_tokens(source, span)
    for i in range(len(toks) - 1):
        word = token_text(toks[i])
        prev = _raw_at(toks, i - 1)
        # Opening a statement, `Date.Hi` compiles and raises 424 at run time.
        if (
            word not in _NO_QUALIFIER_WORDS
            or toks[i + 1].raw_text != "."
            or prev == "."
            or prev == "!"
            or (i == 0 and word == "date")
        ):
            continue
        error = (
            "Method not valid without suitable object"
            if i == 0 and word == "print"
            else "Syntax error"
        )
        push(
            "reservedKeywordInExpression",
            f"'{toks[i].raw_text}' is a reserved word and cannot qualify a member, even when a "
            f"module bears the name. This is a VBE compile error: {error}.",
            Span(span.start + toks[i].start, span.start + toks[i].end),
        )
        return


def _value_start(source: str, span: Span, toks: Sequence[VbaToken]) -> int:
    """Where an assignment's value starts, or -1 for any other statement."""
    bare = bare_assignment_target(source, span)
    if bare is None or len(bare[2]) == 0:
        return -1
    # Both are relative to the statement's start.
    first = bare[2][0]
    return next((k for k, tok in enumerate(toks) if tok.start == first.start), -1)


def _check_declaration_keywords(source: str, group: VariableGroupNode, push: PushFn) -> None:
    """Array bounds and a Const's value: `Dim a(Implements) As Long`, `Const K = Dim`."""
    for decl in group.declarations:
        toks = statement_tokens(source, decl.span)
        eq = (
            next((k for k, tok in enumerate(toks) if tok.raw_text == "="), -1)
            if group.is_const
            else -1
        )
        if eq >= 0:
            value = toks[eq + 1 :]
            if len(value) > 0:
                _check_value_keywords(
                    source,
                    Span(decl.span.start + value[0].start, decl.span.end),
                    "const",
                    push,
                )
            continue
        _check_value_keywords(source, decl.span, "statement", push)


def _check_enum_lines(
    source: str,
    member: EnumNode,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
) -> None:
    """An Enum line that is not `name [= value]`."""
    for line in member.members:
        if activity is not None and activity.is_inactive(line.span):
            continue
        toks = statement_tokens(source, line.span)
        name = _at(toks, 0)
        if name is None:
            continue
        # `.asdf`. A number, `123 = 2`, is invalid-identifier-start's.
        if name.kind in (TokenKind.PUNCTUATION, TokenKind.OPERATOR, TokenKind.UNKNOWN):
            text = js_trim(source[line.span.start : line.span.end])
            push(
                "malformedStatement",
                f"'{text}' is no Enum member: a member is a name, with = and a value if it has "
                "one. This is a VBE compile error: Invalid inside Enum.",
                line.span,
            )
            continue
        nxt = _at(toks, 1)
        if (
            nxt is None
            or nxt.raw_text == "="
            or (nxt.start == name.end and _TYPE_CHARACTER_RE.search(nxt.raw_text))
        ):
            continue
        operator = nxt.kind is TokenKind.OPERATOR
        push(
            "malformedStatement",
            f"'{nxt.raw_text}' follows Enum member '{name.raw_text}' where only = can. This is a "
            "VBE compile error: Expected: expression."
            if operator
            else f"'{nxt.raw_text}' follows Enum member '{name.raw_text}': a member is a name, "
            "with = and a value if it has one. This is a VBE compile error: Invalid inside Enum.",
            Span(line.span.start + nxt.start, line.span.start + nxt.end),
        )


_REM_DIRECTIVE_EFFECT: Mapping[str, str] = {
    "if": "opens no #If block, so the #Else, #ElseIf or #End If after it has no #If",
    "elseif": "starts no new arm: it belongs to the arm above it",
    "else": "starts no new arm: it belongs to the arm above it",
    "end": "closes no #If block",
    "endif": "closes no #If block",
}


def _check_directive_rem(
    source: str, toks: Sequence[VbaToken], hash_index: int, push: PushFn
) -> None:
    """`Rem` on a directive line: the VBE does not read it as a comment there
    (XLIDE issue #1321)."""
    # The lines the parser reads as no directive; one after a colon is
    # directive-trailing-statement's.
    rem = directive_rem(toks, hash_index)
    if rem is None or toks[hash_index].start not in rem_directive_starts(source):
        return
    keyword = token_text(_at(toks, hash_index + 1))
    span = Span(toks[hash_index].start, rem.start + len("Rem"))
    effect = _REM_DIRECTIVE_EFFECT.get(keyword)
    if effect is not None:
        push(
            "malformedStatement",
            "Rem does not start a comment on a compiler-directive line, so the VBE does not "
            f"read this line as a directive at all: it {effect}. Start the comment with ' "
            "instead. This is a VBE compile error.",
            span,
        )
        return
    at = toks.index(rem, hash_index)
    if at == hash_index + 2:
        error = "Expected: identifier"
    else:
        before = _at(toks, at - 1)
        error = (
            "Expected: expression"
            if before is not None and before.raw_text == "="
            else "Expected: end of statement"
        )
    push(
        "malformedStatement",
        "Rem does not start a comment on a #Const line: the VBE reads it as a word. Start the "
        f"comment with ' instead. This is a VBE compile error: {error}.",
        span,
    )


def _check_const_name(toks: Sequence[VbaToken], hash_index: int, push: PushFn) -> bool:
    """`#Const Empty = 1`: a reserved word cannot name a #Const (XLIDE issue
    #1321). True when reported, which is then the line's one error."""
    name = _at(toks, hash_index + 2)
    # The lexer reads the attribute names and LineInput as identifiers, but
    # the VBE refuses them too: `#Const vb_name = 1`. A bracketed name is
    # allowed, `#Const [Rem] = 1` (both measured in Excel 16.0).
    if (
        token_text(_at(toks, hash_index + 1)) != "const"
        or name is None
        or (name.kind is not TokenKind.KEYWORD and name.kind is not TokenKind.IDENTIFIER)
        or not is_reserved_identifier(name.raw_text)
    ):
        return False
    push(
        "malformedStatement",
        f"'{name.raw_text}' is a reserved word, so it cannot name a #Const. This is a VBE "
        "compile error: Expected: identifier.",
        Span(name.start, name.end),
    )
    return True


def _logical_line_start(tokens: Sequence[VbaToken], i: int) -> int:
    """The start of the first token of the logical line holding ``tokens[i]``:
    a continuation leaves no newline."""
    first = i
    while first > 0 and tokens[first - 1].kind is not TokenKind.NEWLINE:
        first -= 1
    return tokens[first].start
