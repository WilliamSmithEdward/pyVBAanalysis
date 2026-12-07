"""The drawing methods' special forms.

Ported from xlide_vscode/src/analyzer/diagnostics/drawingForms.ts. An Access report
draws with Line, Circle, PSet and Scale, and writes with Print, as a VB6 form
does, and the VBE reads their arguments in forms of their own rather than as an
argument list:

  Me.Line (0, 0)-(100, 100), vbRed, BF
  Me.Line Step(10, 10)-Step(100, 100), , B
  Me.Circle (100, 100), 50, vbBlue, 0, 3.14, 0.5
  Me.PSet Step(1, 1), vbRed
  Me.Scale (0, 0)-(10, 10)
  Me.Print "x"; "y", 1;

Through any object, `Me.`, a variable As Report or `Me.Report.`, as bare. Step and
the B and BF flags name no variable. The VBE refuses `Me.Line (0, 0)` with no end,
a flag other than B or BF, `Me.Circle 100, 50` with no parentheses, `Me.Circle
(1, 1)` with no radius, `Me.Scale (0, 0)` with one point, and any of them after a
With block's bare dot, each a Syntax error (measured in Access 16.0 through
the VBE oracle). The rules that read an argument list skip a statement this module
recognises, and the malformed-statement rule reports the refused ones.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass

from ..identity_cache import IdentityLru
from ..lexer.token_helpers import (
    is_ident_like,
    match_paren_from,
    token_word,
    tokens_without_leading_line_number,
)
from ..lexer.token_kinds import TokenKind, VbaToken
from ..lexer.tokenize import tokenize_cached
from ..parser.nodes import Span

_METHODS = frozenset({"line", "circle", "pset", "scale", "print"})


@dataclass(frozen=True, slots=True)
class DrawingForm:
    """A statement that calls a drawing method in its special form."""

    method: str
    # The method's name.
    name: Span
    # The whole statement.
    statement: Span
    # Step and the B or BF flag: words of the form, not names.
    form_words: tuple[Span, ...]
    # Why the VBE refuses the statement, a Syntax error; None where it compiles.
    refused: str | None = None


# One scan per token array (upstream keeps the last source's).
_FORMS_BY_TOKENS = IdentityLru(capacity=8)


def drawing_forms(source: str) -> Mapping[int, DrawingForm]:
    """The module's drawing statements, keyed by where the method's name starts."""
    tokens = tokenize_cached(source)
    cached: dict[int, DrawingForm] | None = _FORMS_BY_TOKENS.get(tokens)
    if cached is not None:
        return cached
    forms: dict[int, DrawingForm] = {}
    statement: list[VbaToken] = []

    def flush() -> None:
        nonlocal statement
        form = _drawing_form(statement) if len(statement) > 1 else None
        if form is not None:
            forms[form.name.start] = form
        statement = []

    for tok in tokens:
        if tok.kind is TokenKind.COMMENT:
            continue
        if tok.kind is TokenKind.NEWLINE or tok.kind is TokenKind.COLON:
            flush()
            continue
        statement.append(tok)
        # A one-line If's branches are statements of their own.
        word = token_word(tok)
        if word in ("then", "else"):
            statement = []
    flush()
    _FORMS_BY_TOKENS.put(forms, tokens)
    return forms


def drawing_form_at(source: str, offset: int) -> DrawingForm | None:
    """The drawing statement holding an offset, if any."""
    for form in drawing_forms(source).values():
        if form.statement.start <= offset < form.statement.end:
            return form
    return None


def is_drawing_form_word(source: str, span: Span) -> bool:
    """Whether a name is one of a drawing statement's Step or flag words."""
    form = drawing_form_at(source, span.start)
    return form is not None and any(word.start == span.start for word in form.form_words)


def _raw(toks: Sequence[VbaToken], index: int) -> str | None:
    return toks[index].raw_text if 0 <= index < len(toks) else None


def _drawing_form(all_tokens: Sequence[VbaToken]) -> DrawingForm | None:
    toks = tokens_without_leading_line_number(all_tokens)
    leading_dot = _raw(toks, 0) == "."
    # The target: `Line`, `Me.Line`, `r.Line`, `Me.Report.Line`, `Reports("R").Line`.
    i = 1 if leading_dot else 0
    names = 0
    while True:
        if i >= len(toks) or not is_ident_like(toks[i]):
            return None
        names += 1
        after = i + 1
        if _raw(toks, after) == "(":
            close = match_paren_from(toks, after)
            if close < 0 or _raw(toks, close + 1) not in (".", "!"):
                break
            after = close + 1
        if _raw(toks, after) not in (".", "!"):
            break
        i = after + 1
    method = token_word(toks[i])
    if method not in _METHODS:
        return None
    qualified = leading_dot or names > 1
    # A bare Print is the statement's own, and a bare one of the others only
    # needs its Step and flag words known.
    if not qualified and method == "print":
        return None
    args = toks[i + 1 :]
    shape = _read_shape(method, args, qualified)
    if shape is None:
        return None
    words, shape_refused = shape
    # Only the qualified forms were measured refused.
    refused: str | None = None
    if qualified:
        refused = shape_refused
        if refused is None and leading_dot and method != "print":
            raw = toks[i].raw_text
            refused = (
                f"'.{raw}' after a With block's dot cannot take its special form: "
                f"name the object, `Me.{raw}`. {_SYNTAX}"
            )
    return DrawingForm(
        method=method,
        name=Span(toks[i].start, toks[i].end),
        statement=Span(toks[0].start, toks[-1].end),
        form_words=tuple(Span(word.start, word.end) for word in words),
        refused=refused,
    )


def _read_point(args: Sequence[VbaToken], at: int, words: list[VbaToken]) -> int:
    """Reads a point, `(x, y)` or `Step(x, y)`, from `at`: the index after it, or -1
    where there is none."""
    open_index = at
    if at < len(args) and token_word(args[at]) == "step" and _raw(args, at + 1) == "(":
        open_index = at + 1
    if _raw(args, open_index) != "(":
        return -1
    close = match_paren_from(args, open_index)
    if close < 0 or not _has_top_level_comma(args, open_index + 1, close):
        return -1
    if open_index > at:
        words.append(args[at])
    return close + 1


def _has_top_level_comma(toks: Sequence[VbaToken], start: int, stop: int) -> bool:
    depth = 0
    for i in range(start, stop):
        text = toks[i].raw_text
        if text == "(":
            depth += 1
        elif text == ")":
            depth -= 1
        elif text == "," and depth == 0:
            return True
    return False


def _trailing_slots(args: Sequence[VbaToken], start: int) -> list[list[VbaToken]] | None:
    """The arguments after the point or points, split at top-level commas."""
    if start >= len(args):
        return []
    if args[start].raw_text != ",":
        return None
    slots: list[list[VbaToken]] = []
    depth = 0
    slot: list[VbaToken] = []
    for i in range(start + 1, len(args)):
        text = args[i].raw_text
        if text == "," and depth == 0:
            slots.append(slot)
            slot = []
            continue
        if text == "(":
            depth += 1
        elif text == ")":
            depth -= 1
        slot.append(args[i])
    slots.append(slot)
    return slots


_SYNTAX = "This is a VBE compile error: Syntax error."

_Shape = tuple[list[VbaToken], str | None]


def _read_shape(method: str, args: Sequence[VbaToken], qualified: bool) -> _Shape | None:
    words: list[VbaToken] = []
    if method == "print":
        return words, None
    if method == "scale":
        if not args:
            return (words, None) if qualified else None
        first = _read_point(args, 0, words)
        if first == len(args):
            return words, f"Scale takes two points, `(x1, y1)-(x2, y2)`, or none to reset. {_SYNTAX}"
        second = _read_point(args, first + 1, words) if first > 0 and _raw(args, first) == "-" else -1
        return (words, None) if second == len(args) else None
    if method in ("circle", "pset"):
        if not args:
            return None
        end = _read_point(args, 0, words)
        if end < 0:
            if not qualified:
                return None
            display = "Circle" if method == "circle" else "PSet"
            return words, f"{display} takes its point in parentheses, `(x, y)` or `Step(x, y)`. {_SYNTAX}"
        if method == "circle" and end == len(args):
            return words, f"Circle takes a radius after its center: `(x, y), radius`. {_SYNTAX}"
        return (words, None) if _trailing_slots(args, end) is not None else None
    # line
    at = 0
    if _raw(args, 0) != "-":
        at = _read_point(args, 0, words)
        if at < 0:
            return None
        if _raw(args, at) != "-":
            return words, (
                "Line draws to a second point: `(x1, y1)-(x2, y2)`, or `-(x2, y2)` from the "
                f"last one. {_SYNTAX}"
            )
    end = _read_point(args, at + 1, words)
    if end < 0:
        return words, (
            f"Line draws to a second point in parentheses, `-(x2, y2)` or `-Step(x2, y2)`. {_SYNTAX}"
        )
    slots = _trailing_slots(args, end)
    if slots is None or len(slots) > 2:
        return words, f"Line takes a color and the B or BF flag after its points, and nothing more. {_SYNTAX}"
    flag = slots[1] if len(slots) > 1 else None
    if flag:
        word = token_word(flag[0]) if len(flag) == 1 else ""
        if word not in ("b", "bf"):
            # The Syntax error stands for the flag; it is no undeclared name.
            if len(flag) == 1:
                words.append(flag[0])
            return words, f"Line's last argument is the flag B, a box, or BF, a filled box. {_SYNTAX}"
        words.append(flag[0])
    return words, None
