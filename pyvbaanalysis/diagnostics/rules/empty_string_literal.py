"""Rule: empty string literal style/performance (XLIDE issue #353).

Ported from xlide_vscode/src/analyzer/diagnostics/rules/emptyStringLiteral.ts.

`""` allocates an empty BSTR in VBA, whereas `vbNullString` is a null BSTR
pointer with zero allocation.

Deliberately skips every context where `vbNullString` is invalid syntax or
changes runtime behavior:
  - `Attribute` lines (`Attribute VB_Description = ""`)
  - Conditional compilation directives (`#Const`, `#If`, `#ElseIf`)
  - `Declare` statements (`Lib ""`, `Alias ""`, external `Optional` defaults)
  - `StrPtr("")` / `VBA.StrPtr("")` (`StrPtr("") <> 0`, `StrPtr(vbNullString) = 0`)
  - Arguments to `Declare`d external DLL/Win32 procedures, where C APIs often
    distinguish a NULL pointer (`vbNullString`) from an empty string buffer (`""`)
  - Inactive `#If` arms
"""

from __future__ import annotations

from collections.abc import Sequence

from ...conditional import ConditionalActivityTracker
from ...lexer.token_kinds import TokenKind, VbaToken
from ...lexer.tokenize import tokenize_cached
from ...parser.nodes import AttributeNode, DeclareNode, ModuleNode, Span
from ..context import PushFn


def _offset_in_spans(offset: int, spans: Sequence[Span]) -> bool:
    for span in spans:
        if span.start <= offset < span.end:
            return True
    return False


def _logical_statements(tokens: Sequence[VbaToken]) -> list[list[VbaToken]]:
    """Split a token stream into logical statements (separated by newline or colon),
    dropping comments. Preserves original token offsets."""
    statements: list[list[VbaToken]] = []
    current: list[VbaToken] = []
    for token in tokens:
        if token.kind is TokenKind.COMMENT:
            continue
        if token.kind is TokenKind.NEWLINE or token.kind is TokenKind.COLON:
            if current:
                statements.append(current)
                current = []
            continue
        current.append(token)
    if current:
        statements.append(current)
    return statements


def _is_pointer_sensitive_call_arg(
    stmt: Sequence[VbaToken],
    index: int,
    external_names: set[str],
) -> bool:
    """True when `index` is directly inside a call to `StrPtr(...)` (or
    `VBA.StrPtr(...)`), or inside a call to a `Declare`d external DLL procedure."""
    # 1. Direct parenthesized argument: check enclosing call frame(s) on the paren stack.
    paren_calls: list[str] = []
    for i in range(index):
        tok = stmt[i]
        if tok.kind is TokenKind.PUNCTUATION and tok.raw_text == "(":
            prev = stmt[i - 1] if i > 0 else None
            name = (
                prev.raw_text.lower()
                if prev is not None
                and (prev.kind is TokenKind.IDENTIFIER or prev.kind is TokenKind.KEYWORD)
                else ""
            )
            paren_calls.append(name)
        elif tok.kind is TokenKind.PUNCTUATION and tok.raw_text == ")":
            if paren_calls:
                paren_calls.pop()

    # Check immediate enclosing call for StrPtr(...) and any enclosing call for external Declare.
    innermost = paren_calls[-1] if paren_calls else ""
    if innermost == "strptr":
        return True
    for callee in paren_calls:
        if callee and callee in external_names:
            return True

    # 2. Parenless statement call to a Declared external sub: `ApiSub arg1, ""` or `Call ApiSub(...)`.
    if external_names and not paren_calls:
        head = stmt[0] if stmt else None
        if head is not None and (
            head.kind is TokenKind.IDENTIFIER or head.kind is TokenKind.KEYWORD
        ):
            head_lower = head.raw_text.lower()
            if head_lower in external_names and index > 0:
                return True

    return False


def check_empty_string_literals(
    source: str,
    mod: ModuleNode,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
) -> None:
    """Report `""` string literals where `vbNullString` avoids a BSTR allocation."""
    # Fast exit: modules without two adjacent quotes cannot hold `""`.
    if '""' not in source:
        return

    skip_spans: list[Span] = []
    external_names: set[str] = set()
    for member in mod.members:
        if isinstance(member, DeclareNode):
            skip_spans.append(member.span)
            if member.name:
                external_names.add(member.name.lower())
        elif isinstance(member, AttributeNode):
            skip_spans.append(member.span)

    tokens = tokenize_cached(source)
    for stmt in _logical_statements(tokens):
        if not stmt:
            continue
        first = stmt[0]

        # Conditional compilation directives (`#Const`, `#If`, `#ElseIf`) cannot use `vbNullString`.
        if first.kind is TokenKind.DIRECTIVE:
            continue

        # Module or procedure-level `Attribute` lines require literal strings.
        if (
            first.kind is TokenKind.KEYWORD or first.kind is TokenKind.IDENTIFIER
        ) and first.raw_text.lower() == "attribute":
            continue

        for i, token in enumerate(stmt):
            if token.kind is not TokenKind.STRING_LITERAL or token.raw_text != '""':
                continue

            token_span = Span(token.start, token.end)
            if activity is not None and activity.is_inactive(token_span):
                continue

            if _offset_in_spans(token.start, skip_spans):
                continue

            if _is_pointer_sensitive_call_arg(stmt, i, external_names):
                continue

            push(
                "emptyStringLiteral",
                'Empty string literal "" allocates a BSTR; use vbNullString instead.',
                token_span,
            )
