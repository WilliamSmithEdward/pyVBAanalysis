"""Procedure-local control-flow label collection.

Ported from the analysis-core subset of
xlide_vscode/src/analyzer/flow/procedureLabels.ts. Collects label declarations
and references (GoTo / GoSub / Resume / On Error GoTo / On n GoTo / On n GoSub)
within a single procedure, honoring conditional-compilation activity. The
completion/definition editor helpers in the TypeScript source are out of scope
and are not ported.
"""

from __future__ import annotations

import re
from collections.abc import Iterator, Sequence
from dataclasses import dataclass

from ..conditional import ConditionalActivityTracker
from ..lexer.keyword_table import is_reserved_identifier
from ..lexer.token_helpers import (
    cached_statement_tokens,
    split_top_level_token_groups,
    starts_physical_line,
    token_name,
    token_word,
    tokens_without_leading_line_number,
)
from ..lexer.token_kinds import TokenKind, VbaToken
from ..parser.nodes import (
    BodyNode,
    IfBlockNode,
    LeafStatementNode,
    ProcedureNode,
    Span,
    VariableGroupNode,
    is_leaf_statement,
)
from ..parser.parse_module import parse_module
from ..parser.statement_walk import for_each_statement

_DECIMAL_LABEL_RE = re.compile(r"^\d+$")


@dataclass(frozen=True, slots=True)
class VbaProcedureLabel:
    """A label declaration or reference site within a procedure."""

    key: str
    text: str
    span: Span
    kind: str  # "name" | "line"


@dataclass(frozen=True, slots=True)
class VbaProcedureLabelReference:
    """A label reference, tagged with the statement form that targets it."""

    key: str
    text: str
    span: Span
    kind: str  # "name" | "line"
    # goto | gosub | resume | on-error-goto | on-goto | on-gosub
    statement_kind: str


def collect_procedure_labels(
    source: str, procedure: ProcedureNode, activity: ConditionalActivityTracker | None = None
) -> dict[str, VbaProcedureLabel]:
    """The first declaration of each distinct label key in the procedure."""
    labels: dict[str, VbaProcedureLabel] = {}
    for label in collect_procedure_label_declarations(source, procedure, activity):
        if label.key not in labels:
            labels[label.key] = label
    return labels


def _physical_line_span_at_offset(source: str, offset: int) -> Span:
    safe = max(0, min(offset, len(source)))
    before = source.rfind("\n", 0, max(0, safe - 1) + 1)
    start = 0 if before < 0 else before + 1
    after = source.find("\n", safe)
    end = len(source) if after < 0 else after
    if end > start and source[end - 1] == "\r":
        end -= 1
    return Span(start, end)


def collect_procedure_label_declarations(
    source: str, procedure: ProcedureNode, activity: ConditionalActivityTracker | None = None
) -> list[VbaProcedureLabel]:
    """Every active label declaration in the procedure, in source order."""
    labels: list[VbaProcedureLabel] = []
    seen_starts: set[int] = set()

    def collect_span(span: Span | None) -> None:
        if span is None or span.end <= span.start or span.start in seen_starts:
            return
        seen_starts.add(span.start)
        labels.extend(statement_label_declarations(source, span))

    # Explicit stack of pending items (node iterator or deferred closing-line
    # Span) so deeply nested blocks never recurse in Python.
    stack: list[Iterator[BodyNode] | Span] = [iter(procedure.body)]
    while stack:
        top = stack[-1]
        if isinstance(top, Span):
            stack.pop()
            collect_span(top)
            continue
        node = next(top, None)
        if node is None:
            stack.pop()
            continue
        if activity is not None and activity.is_inactive(node.span):
            continue
        if is_leaf_statement(node) or isinstance(node, VariableGroupNode):
            collect_span(node.span)
            continue
        if isinstance(node, IfBlockNode):
            if node.closed:
                stack.append(
                    _physical_line_span_at_offset(source, max(node.span.start, node.span.end - 1))
                )
            for branch in reversed(node.branches):
                if activity is not None and activity.is_inactive(branch.header_span):
                    continue
                stack.append(iter(branch.body))
                stack.append(branch.header_span)
            continue
        child_body = getattr(node, "body", None)
        if isinstance(child_body, list):
            if getattr(node, "closed", False):
                stack.append(
                    _physical_line_span_at_offset(source, max(node.span.start, node.span.end - 1))
                )
            stack.append(iter(child_body))
            collect_span(_physical_line_span_at_offset(source, node.span.start))
    return labels


def collect_procedure_label_references(
    source: str, procedure: ProcedureNode, activity: ConditionalActivityTracker | None = None
) -> list[VbaProcedureLabelReference]:
    """Every active label reference in the procedure, in source order."""
    refs: list[VbaProcedureLabelReference] = []

    def visit(stmt: LeafStatementNode) -> None:
        refs.extend(statement_label_references(source, stmt.span))

    for_each_statement(procedure.body, visit, activity)
    return refs


def statement_label_references(source: str, span: Span) -> list[VbaProcedureLabelReference]:
    """Label references targeted by a single statement (GoTo/GoSub/Resume/On...)."""
    return _label_references_in(
        tokens_without_leading_line_number(cached_statement_tokens(source, span.start, span.end)),
        span,
    )


def _label_references_in(
    tokens: Sequence[VbaToken], span: Span, first_word: str | None = None
) -> list[VbaProcedureLabelReference]:
    toks = tokens
    if first_word is None:
        first_word = token_word(_at(toks, 0))
    if not toks:
        return []
    if first_word == "on":
        # `On Local Error GoTo 0` is `On Error GoTo 0` (XLIDE issue #98): drop the
        # Local so the target reads the same way.
        if token_word(_at(toks, 1)) == "local" and token_word(_at(toks, 2)) == "error":
            toks = [toks[0], *toks[2:]]
        return _on_statement_label_references(toks, span)
    refs: list[VbaProcedureLabelReference] = []
    for i, tok in enumerate(toks):
        word = first_word if i == 0 else token_word(tok)
        # Member calls like `Application.Goto rng`, `Selection.GoTo wdGoToLine`,
        # or `obj.Resume state` are not label jumps.
        prev_tok = _at(toks, i - 1)
        if prev_tok is not None and prev_tok.raw_text in (".", "!"):
            continue
        if word in ("goto", "gosub"):
            if word == "goto" and _is_on_error_goto_disable_at(toks, i):
                continue
            refs.extend(_label_references_after(toks, span, i + 1, word))
            continue
        if word == "resume":
            next_tok = _at(toks, i + 1)
            # `Resume 0` (and `Resume 00`) is `Resume`: it runs the statement
            # that failed again, and names no label (measured in Excel 16.0).
            if (
                next_tok is None
                or token_word(next_tok) == "next"
                or (
                    next_tok.kind is TokenKind.INTEGER_LITERAL
                    and _normalized_decimal_label(next_tok.raw_text) == "0"
                )
            ):
                continue
            ref = _label_reference_after(toks, span, i + 1, "resume")
            if ref is not None:
                refs.append(ref)
    return refs


def _on_statement_label_references(
    toks: Sequence[VbaToken], span: Span
) -> list[VbaProcedureLabelReference]:
    if token_word(_at(toks, 1)) == "error":
        if token_word(_at(toks, 2)) == "resume" and token_word(_at(toks, 3)) == "next":
            return []
        if token_word(_at(toks, 2)) != "goto":
            return []
        if _at(toks, 3) is None or _on_error_goto_disable_target(toks, 3):
            return []
        ref = _label_reference_after(toks, span, 3, "on-error-goto")
        return [ref] if ref is not None else []
    flow_index = _on_flow_index(toks)
    if flow_index < 0:
        return []
    statement_kind = "on-gosub" if token_word(toks[flow_index]) == "gosub" else "on-goto"
    refs: list[VbaProcedureLabelReference] = []
    for group in split_top_level_token_groups(toks, flow_index + 1, ","):
        ref = _label_reference_group(group, span, statement_kind)
        if ref is not None:
            refs.append(ref)
    return refs


def _on_flow_index(toks: Sequence[VbaToken]) -> int:
    for i, tok in enumerate(toks):
        if i > 0 and token_word(tok) in ("goto", "gosub"):
            return i
    return -1


def _on_error_goto_disable_target(toks: Sequence[VbaToken], index: int) -> bool:
    target = _at(toks, index)
    if target is None:
        return False
    if target.kind is TokenKind.INTEGER_LITERAL and _normalized_decimal_label(target.raw_text) == "0":
        return True
    next_tok = _at(toks, index + 1)
    return (
        target.raw_text == "-"
        and next_tok is not None
        and next_tok.kind is TokenKind.INTEGER_LITERAL
        and _normalized_decimal_label(next_tok.raw_text) == "1"
    )


def _is_on_error_goto_disable_at(toks: Sequence[VbaToken], goto_index: int) -> bool:
    is_on_error = (
        token_word(_at(toks, goto_index - 2)) == "on"
        and token_word(_at(toks, goto_index - 1)) == "error"
    ) or (
        token_word(_at(toks, goto_index - 3)) == "on"
        and token_word(_at(toks, goto_index - 2)) == "local"
        and token_word(_at(toks, goto_index - 1)) == "error"
    )
    return is_on_error and _on_error_goto_disable_target(toks, goto_index + 1)


def _label_references_after(
    toks: Sequence[VbaToken], base: Span, index: int, statement_kind: str
) -> list[VbaProcedureLabelReference]:
    rest = list(toks[index:])
    end = next((j for j, tok in enumerate(rest) if token_word(tok) == "else"), -1)
    selected = rest[:end] if end >= 0 else rest
    refs: list[VbaProcedureLabelReference] = []
    for group in split_top_level_token_groups(selected, 0, ","):
        ref = _label_reference_group(group, base, statement_kind)
        if ref is not None:
            refs.append(ref)
    return refs


def _label_reference_after(
    toks: Sequence[VbaToken], base: Span, index: int, statement_kind: str
) -> VbaProcedureLabelReference | None:
    group = list(toks[index:])
    end = -1
    for j, tok in enumerate(group):
        if tok.raw_text == "," or token_word(tok) == "else":
            end = j
            break
    selected = group[:end] if end >= 0 else group
    return _label_reference_group(selected, base, statement_kind)


def _label_reference_group(
    group: Sequence[VbaToken], base: Span, statement_kind: str
) -> VbaProcedureLabelReference | None:
    content = [tok for tok in group if tok.kind is not TokenKind.COMMENT]
    if (
        len(content) == 2
        and content[0].kind is not TokenKind.INTEGER_LITERAL
        and token_name(content[0]) is not None
        and content[1].start == content[0].end
        and content[1].raw_text in ("%", "&", "!", "#", "@", "$", "^")
    ):
        label = _label_from_token(content[0], base)
        if label is None:
            return None
        return VbaProcedureLabelReference(
            key=label.key,
            text=label.text,
            span=label.span,
            kind=label.kind,
            statement_kind=statement_kind,
        )
    if len(content) != 1:
        return None
    label = _label_from_token(content[0], base)
    if label is None:
        return None
    return VbaProcedureLabelReference(
        key=label.key,
        text=label.text,
        span=label.span,
        kind=label.kind,
        statement_kind=statement_kind,
    )


def _label_from_token(tok: VbaToken, base: Span) -> VbaProcedureLabel | None:
    name = token_name(tok)
    # A reserved word is never a label: `Else:` is the Else of its If with a colon
    # after it (XLIDE issue #129, measured in Excel 16.0: two of them in one
    # procedure compile), the way `Next:` and `End If:` already read.
    if name and is_reserved_identifier(name):
        return None
    if name:
        return VbaProcedureLabel(
            key=f"name:{name.lower()}", text=name, span=_absolute_span(base, tok), kind="name"
        )
    if tok.kind is TokenKind.INTEGER_LITERAL:
        normalized = _normalized_decimal_label(tok.raw_text)
        if normalized is not None:
            return VbaProcedureLabel(
                key=f"line:{normalized}", text=tok.raw_text, span=_absolute_span(base, tok), kind="line"
            )
    return None


def statement_label_declaration(source: str, span: Span) -> VbaProcedureLabel | None:
    """The statement's first label, when it declares any: the line number of `10 L1:`."""
    labels = statement_label_declarations(source, span)
    return labels[0] if labels else None


def jump_target_label_declaration(source: str, span: Span) -> VbaProcedureLabel | None:
    """The statement's first label that a GoTo, GoSub, Resume or On ... GoTo
    anywhere in the module names, or None. Control reaches any other label only
    by falling into it, so a label nothing names, and a line number written for
    Erl, carry what the statements before them knew (XLIDE issue #321, measured
    in Excel 16.0)."""
    labels = statement_label_declarations(source, span)
    if not labels:
        return None
    targets = _module_label_targets(source)
    return next((label for label in labels if label.key in targets), None)


# The label keys each recent module's statements jump to, by source text.
_MODULE_TARGETS: dict[str, frozenset[str]] = {}


def _module_label_targets(source: str) -> frozenset[str]:
    targets = _MODULE_TARGETS.get(source)
    if targets is None:
        keys: set[str] = set()
        for member in parse_module(source).members:
            if isinstance(member, ProcedureNode):
                for ref in collect_procedure_label_references(source, member):
                    keys.add(ref.key)
        if len(_MODULE_TARGETS) >= 8:
            _MODULE_TARGETS.clear()
        targets = frozenset(keys)
        _MODULE_TARGETS[source] = targets
    return targets


def statement_label_declarations(source: str, span: Span) -> list[VbaProcedureLabel]:
    """Every label the statement declares. A line can carry a line number and a
    name both, `10 L1: x = 1`, and each is a target: GoTo 10 and Erl see the
    number, GoTo L1 and Resume L1 the name (XLIDE issue #230, measured in Excel
    16.0). A name is a label only at the start of its physical line, after the
    line number if there is one: in `10: L1:` and `10 L1: L2:` the VBE reads the
    second word as a call."""
    return _label_declarations_in(source, span, cached_statement_tokens(source, span.start, span.end))


_LABEL_TYPE_CHARACTER_RE = re.compile(r"^[%&!#@$^]$")


def _is_label_type_suffix(name: VbaToken, suffix: VbaToken | None, colon_raw: str | None) -> bool:
    """A type character right after a label's name, before its colon: `L1$:`,
    `L1%:` and `L1#:` are the labels L1 (measured in Excel 16.0)."""
    return (
        suffix is not None
        and suffix.start == name.end
        and _LABEL_TYPE_CHARACTER_RE.match(suffix.raw_text) is not None
        and colon_raw == ":"
    )


def _label_declarations_in(
    source: str, span: Span, tokens: Sequence[VbaToken]
) -> list[VbaProcedureLabel]:
    first = _at(tokens, 0)
    if first is None:
        return []
    second_raw = _at(tokens, 2)
    suffixed = (
        first.kind is not TokenKind.INTEGER_LITERAL
        and token_name(first) is not None
        and (
            _is_label_type_suffix(first, _at(tokens, 1), second_raw.raw_text if second_raw is not None else None)
            or (
                len(tokens) == 2
                and _is_label_type_suffix(first, tokens[1], ":")
                and _has_source_colon_after_token(source, span, tokens[1])
            )
        )
    )
    toks = [first, *tokens[2:]] if suffixed else tokens
    if first.kind is not TokenKind.INTEGER_LITERAL and len(toks) >= 2 and toks[1].raw_text != ":":
        return []
    label = _label_from_token(first, span)
    if label is None:
        return []
    if first.kind is TokenKind.INTEGER_LITERAL:
        # A leading decimal integer is a line-label declaration whether or not a
        # statement follows it on the same line.
        suffixed_name = (
            len(toks) == 3
            and toks[1].kind is not TokenKind.INTEGER_LITERAL
            and _is_label_type_suffix(toks[1], toks[2], ":")
            and _has_source_colon_after_token(source, span, toks[2])
        )
        named = (
            _label_from_token(toks[1], span)
            if (
                len(toks) == 2
                and toks[1].kind is not TokenKind.INTEGER_LITERAL
                and _has_source_colon_after_token(source, span, toks[1])
            )
            or suffixed_name
            else None
        )
        return [label, named] if named is not None else [label]
    if not starts_physical_line(source, span.start):
        return []
    second = _at(toks, 1)
    if second is not None and second.raw_text == ":":
        return [label]
    if len(toks) == 1 and (suffixed or _has_source_colon_after_token(source, span, first)):
        return [label]
    return []


def statement_has_unstructured_flow(source: str, span: Span) -> bool:
    """One statement's existing label/error predicates, sharing one token lookup."""
    tokens = cached_statement_tokens(source, span.start, span.end)
    significant = tokens_without_leading_line_number(tokens)
    first = token_word(_at(significant, 0))
    return (
        first == "resume"
        or (first == "on" and token_word(_at(significant, 1)) == "error")
        or len(_label_declarations_in(source, span, tokens)) > 0
        or len(_label_references_in(significant, span, first)) > 0
    )


def _normalized_decimal_label(raw: str) -> str | None:
    if _DECIMAL_LABEL_RE.match(raw) is None:
        return None
    stripped = raw.lstrip("0")
    return stripped if stripped else "0"


def _has_source_colon_after_token(source: str, span: Span, tok: VbaToken) -> bool:
    i = span.start + tok.end
    while i < len(source) and source[i] in (" ", "\t"):
        i += 1
    return i < len(source) and source[i] == ":"


def _absolute_span(base: Span, token: VbaToken) -> Span:
    return Span(base.start + token.start, base.start + token.end)


def _at(tokens: Sequence[VbaToken], i: int) -> VbaToken | None:
    return tokens[i] if 0 <= i < len(tokens) else None
