"""Rule family: statements the VBE refuses by their form or by the type of
what they name (XLIDE issue #213); statement_forms.py holds the #125 family.

Ported from xlide_vscode/src/analyzer/diagnostics/rules/statementTypes.ts.
Each verdict is a full project compile in 64-bit Excel 16.0 (build 20326,
2026-09-30):

- for-variable-in-use: a For or For Each inside another on the same
  control variable, "For control variable already in use".
- for-counter-type: a For counter that is a String, Boolean, object or
  user-defined type, "Type mismatch". Variant, Date and the numbers take.
- for-each-source-type: For Each over an array of a user-defined type or
  of fixed-length strings, fixed or dynamic.
- statement-before-first-case: a statement or label between Select Case
  and its first Case; a comment is fine.
- return-with-value: `Return 5`, "Syntax error". A bare Return is GoSub's.
- with-scalar-target: With on a number, a string or a scalar variable,
  "With object must be user-defined type, Object, or Variant".
- set-requires-object: Set of a user-defined type variable.
- paramarray-passing-mode: ByVal or ByRef on a ParamArray, "Expected:
  identifier".
- udt-value-mismatch and udt-variant-coercion: a user-defined type where
  a single value is needed, and one handed to a Variant.

Issue #216, measured the same way:

- const-value-not-constant and array-bound-not-constant: a Const value or
  a Dim bound that names a variable, "Constant expression required".
  ReDim takes one.
- variable-required: a Const as a For counter or a Mid target, "Variable
  required - can't assign to this expression".
- type-suffix-mismatch: `n% = 2` with n As Long, "Type-declaration
  character does not match declared data type". The suffix of the
  declared type is fine.
- named-argument-not-allowed: InStr, Len, StrComp, Abs, Int, Fix, Sgn and
  the C-conversions but CDec take no named arguments, "Syntax error".

Issue #253, measured the same way:

- lset-type-mismatch: LSet between two different user-defined types,
  either of which holds a variable-length String, a dynamic array, an
  object or a Variant, "Type mismatch". Two Types of fixed-size
  members, and two values of one Type, take it.
- udt-variant-coercion: a user-defined type passed to a method of a
  Collection, an Object or a Variant, `c.Add t`, `o.Add t`.

Issue #1417, measured in Excel, Word, PowerPoint and Access 16.0 (build
20430, 2026-10-22):

- for-bound-array: an array variable, fixed or dynamic and in parentheses
  or not, as a For start, end or Step value, "Type mismatch", whatever the
  counter's type. An element, UBound(a) and a Variant that is not declared
  as an array take.

Issue #1412, measured the same way (2026-10-23):

- redim-bound-array: an array variable as a ReDim bound, lower or upper,
  in parentheses or not, with Preserve or not, in any dimension, "Type
  mismatch". An element, UBound(a) and a Variant take.

Measured in Excel, Word, PowerPoint and Access 16.0 (build 20527,
2026-11-15) through the VBE oracle:

- statement-operand-type: a statement handed a variable of a type it
  refuses. Line Input # and the Mid statement write into a String or a
  Variant, and anything else, a whole array included, is "Type
  mismatch". Load and Unload take an object or a Variant, and a
  literal, a scalar, a user-defined type or a whole array is "Type
  mismatch". Get and Put refuse what is known to be an object and a
  user-defined type holding one at any depth, and Put refuses Nothing,
  "Can not Get or Put an object reference variable or a variable of
  user-defined type containing an object reference"; a whole array of
  objects takes.
"""

from __future__ import annotations

import dataclasses
import re
import unicodedata
from collections.abc import Sequence
from collections.abc import Set as AbstractSet
from dataclasses import dataclass
from typing import Literal

from ...completion.type_completion import ProjectTypeName
from ...conditional import ConditionalActivityTracker
from ...host.host_model import resolve_host_enum
from ...js_compat import JS_WHITESPACE, js_trim
from ...lexer.token_kinds import TokenKind, VbaToken
from ...parser.nodes import (
    AssignmentNode,
    BodyNode,
    CallNode,
    ConditionalDirectiveNode,
    DeclareNode,
    EnumNode,
    ExprNode,
    ForBlockNode,
    IdentifierExpr,
    IfBlockNode,
    ModuleNode,
    ParenExpr,
    ProcedureNode,
    SelectBlockNode,
    Span,
    StatementNode,
    TypeNode,
    VariableGroupNode,
    WithBlockNode,
    iter_body_nodes_in_context,
)
from ...runtime import resolve_runtime_function, resolve_vba_library_qualifier
from ...symbols.name_resolution import BareIdentifierContext, BareIdentifierResolutionScope
from ...symbols.symbol_model import (
    ModuleSymbolKind,
    ModuleSymbols,
    VbaProjectTypeKind,
    VbaSymbol,
    VbaSymbolKind,
)
from ...types.type_inference import def_type_of, procedure_symbol_for, source_identifier_binding
from ...types.type_names import is_known_scalar_type, normalize_type
from ..context import PushFn
from ..statement_operands import statement_operand_roots
from ..type_fields import ModuleTypes, field_chain, is_fixed_array_field, module_types, variable_root
from ..walker import (
    absolute_span,
    active_module_members,
    is_inactive_node,
    match_paren_from,
    raw_expression_tokens,
    statement_tokens,
    statement_tokens_after_leading_label,
    token_name,
    token_text,
    condition_and_branch_spans,
)
from .type_members import unchecked_aggregate_operators

# What a variable holds, as far as these rules care.
_Category = Literal["variant", "number", "date", "string", "boolean", "object", "udt", "class"]

_NUMBER_TYPES = frozenset(
    {"byte", "integer", "long", "longlong", "longptr", "currency", "single", "double", "decimal"}
)

# Words that join two operands, so a user-defined type beside one is used as a value.
_OPERATOR_WORDS = frozenset({"and", "or", "xor", "eqv", "imp", "mod", "like", "not", "is"})

# `/^[ \t]*Def(?:...)\b/im`: JavaScript's `^` under the m flag also follows a lone
# CR, U+2028 and U+2029, and its i flag folds ASCII only.
_DEFTYPE_LINE_RE = re.compile(
    "(?:^|(?<=[\\r\\u2028\\u2029]))[ \\t]*Def(?:Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec"
    "|Date|Str|Obj|Var)\\b",
    re.IGNORECASE | re.MULTILINE | re.ASCII,
)
_LINE_BREAK_RE = re.compile(r"\r|\n")
_LEADING_COLON_RE = re.compile(f"[{JS_WHITESPACE}]*:")


@dataclass(slots=True)
class _Context:
    source: str
    symbols: ModuleSymbols
    project_visible_symbols: Sequence[VbaSymbol] | None
    activity: ConditionalActivityTracker | None
    push: PushFn
    udts: AbstractSet[str]
    enums: AbstractSet[str]
    # Whether an untyped variable is a Variant, which a Deftype line changes.
    untyped_is_variant: bool
    # The Types this module declares, with their fields.
    types: ModuleTypes
    # The project's class, document and UserForm names.
    classes: AbstractSet[str]
    # Whether each module Type holds an object, as far as it has been read.
    holds_object: dict[str, bool | None]
    # The Types and Enums this module declares, lowercased.
    own_types: AbstractSet[str]


def check_statement_types(
    source: str,
    mod: ModuleNode,
    symbols: ModuleSymbols,
    project_visible_symbols: Sequence[VbaSymbol] | None,
    project_types: Sequence[ProjectTypeName] | None,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
) -> None:
    udts: set[str] = set()
    enums: set[str] = set()
    for member in active_module_members(mod, activity):
        if isinstance(member, TypeNode):
            udts.add(member.name.lower())
        elif isinstance(member, EnumNode):
            enums.add(member.name.lower())
    own_types = udts | enums
    classes: set[str] = set()
    for type_ in project_types or []:
        if type_.kind is VbaProjectTypeKind.USER_TYPE:
            udts.add(type_.name.lower())
        elif type_.kind is VbaProjectTypeKind.ENUM:
            enums.add(type_.name.lower())
        else:
            classes.add(type_.name.lower())
    ctx = _Context(
        source=source,
        symbols=symbols,
        project_visible_symbols=project_visible_symbols,
        activity=activity,
        push=push,
        udts=udts,
        enums=enums,
        untyped_is_variant=_DEFTYPE_LINE_RE.search(source) is None,
        types=module_types(source, mod, activity),
        classes=classes,
        holds_object={},
        own_types=own_types,
    )
    for member in active_module_members(mod, activity):
        if isinstance(member, VariableGroupNode):
            _check_declaration_group(ctx, None, member)
        if isinstance(member, (ProcedureNode, DeclareNode)):
            for param in member.params:
                if param.param_array and (param.by_val or param.by_ref):
                    push(
                        "paramArrayPassingMode",
                        "A ParamArray is always passed ByRef, and takes neither ByVal nor ByRef: "
                        f"'{param.name}'. This is a VBE compile error: Expected: identifier.",
                        param.name_span if param.name_span is not None else param.span,
                    )
        if isinstance(member, ProcedureNode):
            proc_sym = procedure_symbol_for(symbols, member)
            _walk_body(ctx, member, proc_sym, member.body)


def _variable_named(ctx: _Context, proc_sym: VbaSymbol | None, name: str) -> VbaSymbol | None:
    """The single variable a bare name binds to, or None."""
    binding = source_identifier_binding(
        ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.EXPRESSION
    )
    if (
        binding.scope is BareIdentifierResolutionScope.UNRESOLVED
        or binding.scope is BareIdentifierResolutionScope.AMBIGUOUS
        or len(binding.definitions) != 1
    ):
        return None
    definition = binding.definitions[0]
    return (
        definition
        if definition.kind
        in (VbaSymbolKind.LOCAL_VARIABLE, VbaSymbolKind.MODULE_VARIABLE, VbaSymbolKind.PARAMETER)
        else None
    )


def _function_return_type_named(ctx: _Context, proc_sym: VbaSymbol | None, name: str) -> str | None:
    """The type a Function of the module or project returns, where it returns no
    array and its type is known: its As clause, or Variant for one of this module
    with none when no Deftype line could type it. Another module's Function with no
    As clause is left unknown, since a Deftype line there may type it."""
    binding = source_identifier_binding(
        ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.EXPRESSION
    )
    if (
        binding.scope is BareIdentifierResolutionScope.UNRESOLVED
        or binding.scope is BareIdentifierResolutionScope.AMBIGUOUS
        or len(binding.definitions) != 1
    ):
        return None
    definition = binding.definitions[0]
    if definition.kind is not VbaSymbolKind.FUNCTION or definition.is_array:
        return None
    if definition.as_type is not None:
        return definition.as_type
    return "Variant" if ctx.untyped_is_variant and definition.module_name == ctx.symbols.module_name else None


def _scalar_function_named(ctx: _Context, proc_sym: VbaSymbol | None, name: str) -> str | None:
    """The scalar type a Function of the module or project returns, when the name is one."""
    binding = source_identifier_binding(
        ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.EXPRESSION
    )
    # VBA's own `CStr(1)`, where no name of the project hides it (XLIDE issue #612,
    # measured in Excel 16.0).
    if binding.scope is BareIdentifierResolutionScope.UNRESOLVED:
        runtime = resolve_runtime_function(name)
        runtime_type = (
            normalize_type(runtime.returns)
            if runtime is not None and runtime.kind == "function"
            else None
        )
        return (
            runtime.returns
            if runtime is not None
            and runtime_type
            and runtime_type != "variant"
            and is_known_scalar_type(runtime_type)
            else None
        )
    if binding.scope is BareIdentifierResolutionScope.AMBIGUOUS or len(binding.definitions) != 1:
        return None
    definition = binding.definitions[0]
    type_ = normalize_type(definition.as_type)
    return (
        definition.as_type
        if (
            definition.kind is VbaSymbolKind.FUNCTION
            or (definition.kind is VbaSymbolKind.DECLARE and definition.declare_kind == "Function")
        )
        and not definition.is_array
        and type_
        and type_ != "variant"
        and type_ != "object"
        and is_known_scalar_type(type_)
        else None
    )


def _category(ctx: _Context, symbol: VbaSymbol | None) -> _Category | None:
    if symbol is None or symbol.is_array:
        return None
    return _type_category(ctx, symbol.as_type)


def _type_category(ctx: _Context, as_type: str | None) -> _Category | None:
    """category() for a scalar declared As `as_type`."""
    type_ = normalize_type(as_type)
    if not type_:
        return "variant" if ctx.untyped_is_variant else None
    if type_ == "variant":
        return "variant"
    bare_type = type_[type_.rfind(".") + 1 :] if "." in type_ else type_
    vba_qual = resolve_vba_library_qualifier(bare_type)
    if (
        type_ in _NUMBER_TYPES
        or type_ in ctx.enums
        or bare_type in ctx.enums
        or (vba_qual is not None and vba_qual.constants is not None)
        or resolve_host_enum(as_type if as_type is not None else type_) is not None
    ):
        return "number"
    if type_ == "date":
        return "date"
    if type_ == "string":
        return "string"
    if type_ == "boolean":
        return "boolean"
    if type_ == "object":
        return "object"
    if type_ in ctx.udts:
        return "udt"
    # A name no scalar type or Enum claims is a class: Collection, Range, a
    # class module.
    return None if is_known_scalar_type(type_) else "class"


def _walk_body(
    ctx: _Context,
    member: ProcedureNode,
    proc_sym: VbaSymbol | None,
    body: Sequence[BodyNode],
) -> None:
    """walkBody, on an explicit stack: each block's body is walked with the For
    control variables of the blocks around it."""
    # The counters a node's own body is walked with, set as the node is visited
    # and read when its body is entered, which follows at once.
    entered: list[tuple[str, ...]] = [()]

    def enter(node: BodyNode, counters: tuple[str, ...]) -> tuple[str, ...]:
        return entered[0]

    def skip(node: BodyNode) -> bool:
        return is_inactive_node(ctx.activity, node)

    start: tuple[str, ...] = ()
    for node, counters in iter_body_nodes_in_context(body, start, enter, skip):
        inner = counters
        if isinstance(node, VariableGroupNode):
            _check_declaration_group(ctx, proc_sym, node)
        elif isinstance(node, ForBlockNode):
            inner = _check_for(ctx, proc_sym, node, counters)
        elif isinstance(node, SelectBlockNode):
            _check_select_head(ctx, node.body)
        elif isinstance(node, WithBlockNode):
            _check_with_target(ctx, proc_sym, node.span)
        elif isinstance(node, IfBlockNode):
            for branch in node.branches:
                _check_condition(ctx, proc_sym, branch.condition_raw, branch.header_span)
        elif isinstance(node, (StatementNode, AssignmentNode, CallNode)):
            if isinstance(node, StatementNode):
                _check_redim_bounds(ctx, proc_sym, node)
            # A single-line If's branches are statements of their own, and its
            # condition is read up to Then.
            for statement_span in condition_and_branch_spans(ctx.source, node):
                _check_statement(ctx, proc_sym, statement_span)
        entered[0] = inner


def _is_unicode_letter(ch: str) -> bool:
    """`\\p{L}`."""
    return unicodedata.category(ch).startswith("L")


def _is_counter_name(name: str) -> bool:
    """`/^[\\p{L}_][\\p{L}\\p{N}_]*$/u`."""
    if not name or not (name[0] == "_" or _is_unicode_letter(name[0])):
        return False
    return all(ch == "_" or unicodedata.category(ch)[0] in ("L", "N") for ch in name[1:])


def _array_variable_value(ctx: _Context, proc_sym: VbaSymbol | None, expr: ExprNode) -> str | None:
    """The name of the array variable `expr` is, bare or in parentheses, or None."""
    value = expr
    while isinstance(value, ParenExpr):
        value = value.inner
    if not isinstance(value, IdentifierExpr):
        return None
    variable = _variable_named(ctx, proc_sym, value.name)
    return value.name if variable is not None and variable.is_array else None


_REDIM_HEAD_RE = re.compile(
    rf"\A[{JS_WHITESPACE}]*(?:[0-9]+[{JS_WHITESPACE}]+)?ReDim(?![A-Za-z0-9_])", re.IGNORECASE
)


def _check_redim_bounds(ctx: _Context, proc_sym: VbaSymbol | None, node: StatementNode) -> None:
    """`ReDim d(a)`, `ReDim d(1 To (a))`: an array variable as a bound (XLIDE issue #1412)."""
    if node.single_line_if_branches or not _REDIM_HEAD_RE.match(node.raw):
        return
    for bound in statement_operand_roots(node):
        array = _array_variable_value(ctx, proc_sym, bound)
        if array is not None:
            ctx.push(
                "redimBoundArray",
                f"'{array}' is an array, and a ReDim bound must be a single number. This is a VBE "
                "compile error: Type mismatch.",
                bound.span,
            )


def _check_for(
    ctx: _Context,
    proc_sym: VbaSymbol | None,
    node: ForBlockNode,
    counters: tuple[str, ...],
) -> tuple[str, ...]:
    name = js_trim(node.control_variable) if node.control_variable is not None else None
    if not name or not _is_counter_name(name) or node.control_variable_span is None:
        return counters
    key = name.lower()
    if _is_constant_name(ctx, proc_sym, name):
        _variable_required(ctx, name, node.control_variable_span)
    if key in counters:
        ctx.push(
            "forVariableInUse",
            f"'{name}' is already the control variable of an enclosing For. This is a VBE compile "
            "error: For control variable already in use.",
            node.control_variable_span,
        )
    variable = _variable_named(ctx, proc_sym, name)
    for bound in node.bound_expressions or []:
        bound_array = _array_variable_value(ctx, proc_sym, bound)
        if bound_array is not None:
            ctx.push(
                "forBoundArray",
                f"'{bound_array}' is an array, and a For start, end or Step value must be a single value. "
                "This is a VBE compile error: Type mismatch.",
                bound.span,
            )
    if not node.each:
        kind = _category(ctx, variable)
        if variable is not None and variable.is_array:
            ctx.push(
                "forCounterType",
                f"A For counter must be a number, a Date or a Variant, and '{name}' is an array. "
                "This is a VBE compile error: Type mismatch.",
                node.control_variable_span,
            )
        elif kind in ("string", "boolean", "object", "udt", "class") and variable is not None:
            ctx.push(
                "forCounterType",
                f"A For counter must be a number, a Date or a Variant, and '{name}' is declared As "
                f"{variable.as_type}. This is a VBE compile error: Type mismatch.",
                node.control_variable_span,
            )
    elif node.source_expression and node.source_expression_span is not None:
        source_tokens = raw_expression_tokens(node.source_expression)
        source_name = token_name(source_tokens[0]) if len(source_tokens) == 1 else None
        array = _variable_named(ctx, proc_sym, source_name) if source_name else None
        element = normalize_type(array.as_type if array is not None else None)
        if (
            array is not None
            and array.is_array
            and (array.fixed_length is not None or (element is not None and element in ctx.udts))
        ):
            what = (
                "fixed-length strings"
                if array.fixed_length is not None
                else f"the user-defined type {array.as_type}"
            )
            ctx.push(
                "forEachSourceType",
                f"For Each cannot walk '{source_name}', an array of {what}. This is a VBE compile "
                "error: For Each may not be used on array of user-defined type or fixed-length "
                "strings.",
                node.source_expression_span,
            )
    return (*counters, key)


def _check_select_head(ctx: _Context, body: Sequence[BodyNode]) -> None:
    """A statement or label between `Select Case` and its first `Case`."""
    for node in body:
        if is_inactive_node(ctx.activity, node) or isinstance(node, ConditionalDirectiveNode):
            continue
        toks = statement_tokens(ctx.source, node.span)
        if len(toks) == 0:
            continue
        if token_text(toks[0]) == "case":
            return
        ctx.push(
            "statementBeforeFirstCase",
            "Nothing but comments may come between Select Case and its first Case. This is a VBE "
            "compile error: Statements and labels invalid between Select Case and first Case.",
            Span(node.span.start + toks[0].start, node.span.start + toks[-1].end),
        )
        return


def _header_tokens(source: str, span: Span) -> list[VbaToken]:
    """The `With` line's tokens, up to the end of that physical line."""
    found = _LINE_BREAK_RE.search(source, span.start, span.end)
    line_end = found.start() - span.start if found is not None else -1
    toks = statement_tokens(
        source, span if line_end < 0 else Span(span.start, span.start + line_end)
    )
    end = next(
        (
            k
            for k, tok in enumerate(toks)
            if tok.kind is TokenKind.COMMENT or tok.kind is TokenKind.COLON
        ),
        -1,
    )
    return toks if end < 0 else toks[:end]


def _check_with_target(ctx: _Context, proc_sym: VbaSymbol | None, span: Span) -> None:
    toks = _header_tokens(ctx.source, span)
    if token_text(_at(toks, 0)) != "with":
        return
    # `With a(1)` on an array of Long, `With TakeL(1)` on a Function that
    # returns one (XLIDE issue #325, measured in Excel 16.0).
    if (
        len(toks) > 3
        and toks[2].raw_text == "("
        and match_paren_from(toks, 2) == len(toks) - 1
        and token_name(toks[1])
    ):
        name = toks[1].raw_text
        array = _variable_named(ctx, proc_sym, name)
        element = (
            _category(ctx, dataclasses.replace(array, is_array=False))
            if array is not None and array.is_array
            else None
        )
        fn = None if array is not None else _scalar_function_named(ctx, proc_sym, name)
        if element in ("number", "string", "boolean", "date") or fn:
            target_text = "".join(tok.raw_text for tok in toks[1:])
            what = f"a {fn}, what the Function returns" if fn else "an element of a scalar array"
            ctx.push(
                "withScalarTarget",
                f"With needs an object, a user-defined type or a Variant, and '{target_text}' is "
                f"{what}. This is a VBE compile error: With object must be user-defined type, "
                "Object, or Variant.",
                Span(span.start + toks[1].start, span.start + toks[-1].end),
            )
        return
    if len(toks) != 2:
        return
    target = toks[1]
    target_word = token_text(target)
    literal = target.kind in (
        TokenKind.STRING_LITERAL,
        TokenKind.INTEGER_LITERAL,
        TokenKind.FLOAT_LITERAL,
        TokenKind.DATE_LITERAL,
    ) or target_word in ("true", "false")
    target_name = None if literal else token_name(target)
    variable = _variable_named(ctx, proc_sym, target_name) if target_name else None
    kind = _category(ctx, variable) if variable is not None else None
    if (
        literal
        or (variable is not None and variable.is_array)
        or kind in ("number", "string", "boolean", "date")
    ):
        what = (
            "a literal"
            if literal
            else "an array"
            if (variable is not None and variable.is_array)
            else "a scalar"
        )
        ctx.push(
            "withScalarTarget",
            f"With needs an object, a user-defined type or a Variant, and '{target.raw_text}' is "
            f"{what}. This is a VBE compile error: With object "
            "must be user-defined type, Object, or Variant.",
            absolute_span(span, target),
        )


def _check_condition(
    ctx: _Context, proc_sym: VbaSymbol | None, condition_raw: str | None, header_span: Span
) -> None:
    toks = raw_expression_tokens(condition_raw) if condition_raw else []
    name = token_name(toks[0]) if len(toks) == 1 else None
    if name and condition_raw and _category(ctx, _variable_named(ctx, proc_sym, name)) == "udt":
        at = ctx.source.find(js_trim(condition_raw), header_span.start)
        _udt_mismatch(ctx, name, header_span if at < 0 else Span(at, at + len(name)))


def _udt_mismatch(ctx: _Context, name: str, span: Span) -> None:
    ctx.push(
        "udtValueMismatch",
        f"'{name}' is a user-defined type, which cannot be used as a single value here. This is a "
        "VBE compile error: Type mismatch.",
        span,
    )


def _udt_coercion(ctx: _Context, name: str, span: Span) -> None:
    ctx.push(
        "udtVariantCoercion",
        f"'{name}' is a user-defined type, and a Variant cannot hold one declared in a standard "
        "module or a private class. This is a VBE compile error: Only user-defined types defined "
        "in public object modules can be coerced to or from a variant or passed to late-bound "
        "functions.",
        span,
    )


def _at(toks: Sequence[VbaToken], i: int) -> VbaToken | None:
    """`toks[i]` as JavaScript reads it: undefined (None) outside the list."""
    return toks[i] if 0 <= i < len(toks) else None


def _raw_at(toks: Sequence[VbaToken], i: int) -> str | None:
    """`toks[i]?.rawText`."""
    tok = _at(toks, i)
    return tok.raw_text if tok is not None else None


def _article(type_name: str) -> str:
    """`/^[aeiou]/i.test(typeName) ? 'an' : 'a'`."""
    return "an" if type_name[:1] != "" and type_name[0] in "aeiouAEIOU" else "a"


_LITERAL_KINDS = (
    TokenKind.STRING_LITERAL,
    TokenKind.INTEGER_LITERAL,
    TokenKind.FLOAT_LITERAL,
    TokenKind.DATE_LITERAL,
)


def _check_statement(ctx: _Context, proc_sym: VbaSymbol | None, span: Span) -> None:
    toks = statement_tokens_after_leading_label(ctx.source, span)
    if len(toks) == 0:
        return
    _check_type_suffixes(ctx, proc_sym, toks, span)
    _check_named_arguments(ctx, proc_sym, toks, span)
    _check_mid_target(ctx, proc_sym, toks, span)
    _check_operand_types(ctx, proc_sym, toks, span)
    first = token_text(toks[0])
    if first == "return" and len(toks) > 1 and toks[1].kind is not TokenKind.COLON:
        ctx.push(
            "returnWithValue",
            "Return takes no value in VBA: it goes back from a GoSub. Assign the function name "
            "instead. This is a VBE compile error: Syntax error.",
            Span(span.start + toks[0].start, span.start + toks[-1].end),
        )
        return

    def udt_at(i: int) -> str | None:
        tok = _at(toks, i)
        name = token_name(tok) if tok is not None else None
        if (
            not name
            or _raw_at(toks, i - 1) == "."
            or _raw_at(toks, i + 1) == "."
            or _raw_at(toks, i + 1) == "("
        ):
            return None
        return name if _category(ctx, _variable_named(ctx, proc_sym, name)) == "udt" else None

    def at(i: int) -> Span:
        return absolute_span(span, toks[i])

    if first == "set":
        # Me always names this object: it can be a value, and a Let reaches its
        # default member, but nothing can Set it (measured in Excel 16.0). A
        # standard module has no Me, which me-outside-object-module reports.
        if (
            token_text(_at(toks, 1)) == "me"
            and _raw_at(toks, 2) == "="
            and ctx.symbols.module_kind is not ModuleSymbolKind.STANDARD
        ):
            ctx.push(
                "invalidAssignmentTarget",
                "'Me' always refers to this object and cannot be Set to another. This is a VBE "
                "compile error: Invalid use of Me keyword.",
                at(1),
            )
            return
        name = udt_at(1)
        if name and _raw_at(toks, 2) == "=":
            ctx.push(
                "setRequiresObject",
                f"'{name}' is a user-defined type, not an object, so Set cannot assign it. This is "
                "a VBE compile error: Object required.",
                at(1),
            )
        return
    if first == "debug" and _raw_at(toks, 1) == "." and token_text(_at(toks, 2)) == "print":
        # The open parentheses around each token, by whether they hold the
        # arguments of a call. A Type is a value to Print, and so inside
        # grouping parentheses and as an array index, but an argument passes
        # by reference: `Debug.Print Len(t)`, `LenB(t)` and a user Function
        # taking the Type compile (measured in Excel 16.0). The innermost call
        # or index decides, with grouping between them transparent: in
        # `Len(a(t))` the Type is an index, `Len((t))` compiles. Through a
        # variable, `rec.a(t)` indexes a field and `c.Item(t)` coerces the Type
        # to a Variant, each refused; a module name or a project class's
        # variable before the dot may name a procedure that takes the Type.
        def through_value(dot: int) -> bool:
            qualifier_tok = _at(toks, dot - 1)
            qualifier = token_name(qualifier_tok) if qualifier_tok is not None else None
            variable = (
                _variable_named(ctx, proc_sym, qualifier)
                if qualifier is not None and _raw_at(toks, dot - 2) != "."
                else None
            )
            return variable is not None and re.sub(
                r"^.*\.", "", normalize_type(variable.as_type) or ""
            ) not in ctx.classes

        opens: list[str] = []
        for i in range(3, len(toks)):
            raw = toks[i].raw_text
            if raw == "(":
                before_tok = _at(toks, i - 1)
                callee = token_name(before_tok) if i - 1 > 2 and before_tok is not None else None
                qualified = _raw_at(toks, i - 2) == "."
                if before_tok is not None and before_tok.raw_text == ")":
                    opens.append("call")
                elif callee is None:
                    opens.append("group")
                else:
                    if qualified:
                        indexes = through_value(i - 2)
                    else:
                        callee_variable = _variable_named(ctx, proc_sym, callee)
                        indexes = callee_variable is not None and callee_variable.is_array is True
                    opens.append("index" if indexes else "call")
                continue
            if raw == ")":
                if opens:
                    opens.pop()
                continue
            name = udt_at(i)
            innermost = next((open_ for open_ in reversed(opens) if open_ != "group"), None)
            if (
                name
                and innermost != "call"
                and _is_argument_boundary(_at(toks, i - 1))
                and _is_argument_boundary(_at(toks, i + 1))
            ):
                _udt_mismatch(ctx, name, at(i))
    # `LSet n = 5` on a Long, `RSet a = b` on a Type (XLIDE issue #451, measured
    # in Excel 16.0). LSet takes a String or a Type, and runs on a Variant;
    # RSet takes a String or a Variant only.
    if (first == "lset" or first == "rset") and _raw_at(toks, 2) == "=":
        target_name = token_name(_at(toks, 1))
        target = _variable_named(ctx, proc_sym, target_name if target_name is not None else "")
        kind = _category(ctx, target)
        refused = kind in ("number", "boolean", "date") or (first == "rset" and kind == "udt")
        if target is not None and refused and not target.is_array:
            as_type = target.as_type if target.as_type is not None else ""
            error = (
                "LSet allowed only on strings and user-defined types"
                if first == "lset"
                else "RSet allowed only on strings"
            )
            ctx.push(
                "lsetTypeMismatch",
                f"'{toks[1].raw_text}' is {_article(as_type)} {target.as_type}, which "
                f"{toks[0].raw_text} cannot fill. This is a VBE compile error: {error}.",
                Span(span.start + toks[0].start, span.start + toks[1].end),
            )
            return
    if first == "lset" and len(toks) == 4 and toks[2].raw_text == "=":
        _check_lset(ctx, proc_sym, toks, span)
        return
    _check_method_arguments(ctx, proc_sym, toks, span)
    if first == "msgbox":
        start = 2 if _raw_at(toks, 1) == "(" else 1
        name = udt_at(start)
        if name and _is_argument_boundary(_at(toks, start + 1)):
            _udt_coercion(ctx, name, at(start))
        return

    # `a = b`: the target and the value's kinds, when each is a bare name or a
    # literal.
    eq = 2 if first == "let" else 1
    target_name = token_name(_at(toks, eq - 1))
    if _raw_at(toks, eq) == "=" and len(toks) == eq + 2 and target_name:
        target = _variable_named(ctx, proc_sym, target_name)
        target_kind = _category(ctx, target)
        value = toks[eq + 1]
        value_name = token_name(value)
        value_symbol = _variable_named(ctx, proc_sym, value_name) if value_name else None
        value_kind = _category(ctx, value_symbol)
        literal = value.kind in _LITERAL_KINDS
        if target_kind == "udt":
            other_type = (
                value_kind == "udt"
                and value_symbol is not None
                and target is not None
                and normalize_type(value_symbol.as_type) != normalize_type(target.as_type)
            )
            if literal or other_type or value_kind in ("number", "string", "boolean", "date"):
                _udt_mismatch(ctx, target_name, at(eq - 1))
        elif value_kind == "udt" and value_name is not None:
            if target_kind == "variant":
                _udt_coercion(ctx, value_name, at(eq + 1))
            elif target_kind in ("number", "string", "boolean", "date"):
                _udt_mismatch(ctx, value_name, at(eq + 1))
        return

    # A user-defined type beside an operator is used as a value: `t + 1`,
    # `t = u` in an expression. The assignment's own `=` is not one, however
    # long its target: `parents(depth) = cInfo`, `.Items(0).Id = rec`.
    assignment_eq = _first_top_level_equals(toks) if _starts_assignment(toks) else -1
    for i in range(len(toks)):
        name = udt_at(i)
        if not name:
            continue
        before = _at(toks, i - 1)
        after = _at(toks, i + 1)
        operator_before = before is not None and i - 1 != assignment_eq and _is_operator(before)
        operator_after = after is not None and i + 1 != assignment_eq and _is_operator(after)
        if (operator_before or operator_after) and not unchecked_aggregate_operators(
            toks, i - 1, operator_before, i + 1, operator_after
        ):
            _udt_mismatch(ctx, name, at(i))


def _starts_assignment(toks: Sequence[VbaToken]) -> bool:
    """Whether a statement is an assignment by its first token: a name, a
    `.member`, Let, Set, or LSet and RSet, which copy one user-defined type
    into another."""
    first = _at(toks, 0)
    if first is None:
        return False
    word = token_text(first)
    return (
        first.raw_text == "."
        or word in ("let", "set", "lset", "rset")
        or first.kind is TokenKind.IDENTIFIER
        or first.kind is TokenKind.BRACKETED_IDENTIFIER
    )


def _first_top_level_equals(toks: Sequence[VbaToken]) -> int:
    depth = 0
    for i, tok in enumerate(toks):
        raw = tok.raw_text
        depth += 1 if raw == "(" else -1 if raw == ")" else 0
        if depth == 0 and raw == "=":
            return i
    return -1


def _is_operator(tok: VbaToken) -> bool:
    # `Item:=t` names an argument, which udt-variant-coercion reads.
    if tok.kind is TokenKind.OPERATOR:
        return tok.raw_text != "." and tok.raw_text != "!" and tok.raw_text != ":="
    return token_text(tok) in _OPERATOR_WORDS


def _check_lset(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`LSet a = b` between two Types (XLIDE issue #253): refused when they differ and
    either holds a member that is not of fixed size."""
    target_name = token_name(toks[1])
    value_name = token_name(toks[3])
    target = _variable_named(ctx, proc_sym, target_name if target_name is not None else "")
    value = _variable_named(ctx, proc_sym, value_name if value_name is not None else "")
    target_type = normalize_type(target.as_type if target is not None else None)
    value_type = normalize_type(value.as_type if value is not None else None)
    if (
        _category(ctx, target) != "udt"
        or _category(ctx, value) != "udt"
        or not target_type
        or not value_type
        or target_type == value_type
    ):
        return
    held = _variable_size_member(ctx, target_type, 0)
    if held is None:
        held = _variable_size_member(ctx, value_type, 0)
    if not held or target is None or value is None:
        return
    ctx.push(
        "lsetTypeMismatch",
        f"LSet copies '{toks[3].raw_text}' ({value.as_type}) into '{toks[1].raw_text}' "
        f"({target.as_type}), two different user-defined types, and the member {held}. LSet "
        "copies between two types only when every member is of fixed size. This is a VBE "
        "compile error: Type mismatch.",
        Span(span.start + toks[0].start, span.start + toks[3].end),
    )


def _variable_size_member(ctx: _Context, type_: str, depth: int) -> str | None:
    """A member of a module Type that is not of fixed size, described; None when
    every member is, or one is unknown."""
    fields = ctx.types.get(type_)
    if fields is None or depth > 8:
        return None
    for field in fields.values():
        field_type = normalize_type(field.type)
        if field.is_array and not is_fixed_array_field(field):
            return f"'{field.name}' is a dynamic array"
        if not field_type or field_type == "variant":
            return f"'{field.name}' is a Variant"
        if field_type == "string" and field.fixed_length is None:
            return f"'{field.name}' is a variable-length String"
        if field_type in ctx.types:
            nested = _variable_size_member(ctx, field_type, depth + 1)
            if nested:
                return nested
        elif field_type == "object" or field_type == "collection":
            return f"'{field.name}' is an object"
    return None


# VBA's functions measured to refuse a user-defined type for their Variant
# parameter (XLIDE issue #253).
_VARIANT_FUNCTIONS = frozenset(
    {
        "array", "choose", "cvar", "format", "iif", "isarray", "isdate", "isempty", "iserror",
        "ismissing", "isnull", "isnumeric", "isobject", "typename", "vartype",
    }
)  # fmt: skip


def _check_qualified_library_arguments(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`VBA.TypeName(t)`: the qualified forms of VBA's functions refuse a Type as
    the bare ones do; argument-shape-mismatch reads the bare ones."""
    for i in range(len(toks) - 3):
        if (
            token_text(toks[i]) != "vba"
            or _raw_at(toks, i - 1) == "."
            or toks[i + 1].raw_text != "."
            or token_text(toks[i + 2]) not in _VARIANT_FUNCTIONS
            or toks[i + 3].raw_text != "("
        ):
            continue
        depth = 0
        for j in range(i + 4, len(toks)):
            raw = toks[j].raw_text
            if raw == "(":
                depth += 1
            elif raw == ")":
                if depth == 0:
                    break
                depth -= 1
            else:
                name = token_name(toks[j])
                if (
                    depth == 0
                    and name
                    and toks[j - 1].raw_text in (",", "(")
                    and (_raw_at(toks, j + 1) or "") in (",", ")")
                    and _category(ctx, _variable_named(ctx, proc_sym, name)) == "udt"
                ):
                    _udt_coercion(ctx, toks[j].raw_text, absolute_span(span, toks[j]))


_RECEIVER_TYPES = frozenset({"collection", "object", "variant"})


def _check_method_arguments(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`c.Add t`, `o.Add Item:=t`, `Call c.Add(t)`: a user-defined type passed to
    a method of a Collection, an Object or a Variant (XLIDE issue #253)."""
    _check_qualified_library_arguments(ctx, proc_sym, toks, span)
    at = 1 if token_text(_at(toks, 0)) == "call" else 0
    receiver_name = token_name(_at(toks, at))
    receiver = _variable_named(ctx, proc_sym, receiver_name) if receiver_name else None
    receiver_type = normalize_type(receiver.as_type if receiver is not None else None)
    if receiver_type is None and ctx.untyped_is_variant:
        receiver_type = "variant"
    if (
        receiver is None
        or receiver.is_array
        or (receiver_type or "") not in _RECEIVER_TYPES
        or _raw_at(toks, at + 1) != "."
        or not token_name(_at(toks, at + 2))
    ):
        return
    start = at + 3
    end = len(toks)
    if _raw_at(toks, start) == "(" and _raw_at(toks, len(toks) - 1) == ")":
        start += 1
        end -= 1
    depth = 0
    slot_start = start
    for i in range(start, end + 1):
        raw = _raw_at(toks, i)
        if i < end and raw != ",":
            depth += 1 if raw == "(" else -1 if raw == ")" else 0
            continue
        if depth > 0:
            continue
        slot = list(toks[slot_start:i]) if slot_start <= i else []
        slot_start = i + 1
        value = slot[2:] if _raw_at(slot, 1) == ":=" else slot
        name = token_name(value[0]) if len(value) == 1 else None
        if name and _category(ctx, _variable_named(ctx, proc_sym, name)) == "udt":
            _udt_coercion(ctx, name, absolute_span(span, value[0]))


def _is_argument_boundary(tok: VbaToken | None) -> bool:
    """Whether a token ends or begins a Print or MsgBox argument."""
    return (
        tok is None
        or tok.raw_text in (",", ";", ")", "(")
        or tok.kind is TokenKind.COLON
        or token_text(tok) == "print"
    )


def _is_constant_name(ctx: _Context, proc_sym: VbaSymbol | None, name: str) -> bool:
    """A name that binds to a Const or an Enum member."""
    binding = source_identifier_binding(
        ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.EXPRESSION
    )
    return (
        binding.scope is not BareIdentifierResolutionScope.AMBIGUOUS
        and binding.scope is not BareIdentifierResolutionScope.UNRESOLVED
        and len(binding.definitions) > 0
        and all(
            definition.kind in (VbaSymbolKind.CONSTANT, VbaSymbolKind.ENUM_MEMBER)
            for definition in binding.definitions
        )
    )


def _variable_required(ctx: _Context, name: str, span: Span) -> None:
    ctx.push(
        "variableRequired",
        f"'{name}' is a constant, and a constant cannot be assigned to here. This is a VBE "
        "compile error: Variable required - can't assign to this expression.",
        span,
    )


def _check_declaration_group(
    ctx: _Context, proc_sym: VbaSymbol | None, group: VariableGroupNode
) -> None:
    """A Const whose value, or a Dim whose bounds, name a variable: "Constant
    expression required". A ReDim is a statement and never reaches here."""
    for decl in group.declarations:
        if is_inactive_node(ctx.activity, decl):
            continue
        toks = statement_tokens(ctx.source, decl.span)
        read: list[VbaToken] = []
        if group.is_const:
            eq = next((k for k, tok in enumerate(toks) if tok.raw_text == "="), -1)
            read = [] if eq < 0 else toks[eq + 1 :]
        else:
            if decl.fixed_length is not None:
                # `Dim s As String * L` (XLIDE issue #451, measured in Excel 16.0).
                star = next((k for k, tok in enumerate(toks) if tok.raw_text == "*"), -1)
                if star >= 0:
                    read.extend(toks[star + 1 :])
            if decl.is_array and js_trim(decl.array_bounds or "") != "":
                open_ = next((k for k, tok in enumerate(toks) if tok.raw_text == "("), -1)
                depth = 0
                if open_ >= 0:
                    for i in range(open_, len(toks)):
                        raw = toks[i].raw_text
                        depth += 1 if raw == "(" else -1 if raw == ")" else 0
                        if depth == 0:
                            read.extend(toks[open_ + 1 : i])
                            break
        for i, tok in enumerate(read):
            name = token_name(tok)
            if (
                not name
                or _raw_at(read, i - 1) == "."
                or _raw_at(read, i + 1) == "."
                or _raw_at(read, i + 1) == "("
            ):
                continue
            if _variable_named(ctx, proc_sym, name) is None:
                continue
            if group.is_const:
                message = (
                    f"Const '{decl.name}' takes its value from the variable '{name}'. This is a "
                    "VBE compile error: Constant expression required."
                )
            elif decl.fixed_length is not None:
                message = (
                    f"The length of the fixed-length String '{decl.name}' names the variable "
                    f"'{name}'; it must be a constant. This is a VBE compile error: Constant "
                    "expression required."
                )
            else:
                message = (
                    f"The bounds of '{decl.name}' name the variable '{name}'; a Dim needs "
                    "constants there, and ReDim takes a variable. This is a VBE compile error: "
                    "Constant expression required."
                )
            ctx.push(
                "constValueNotConstant" if group.is_const else "arrayBoundNotConstant",
                message,
                absolute_span(decl.span, tok),
            )


# The type each type-declaration character stands for.
_SUFFIX_TYPES = {
    "%": "integer",
    "&": "long",
    "^": "longlong",
    "@": "currency",
    "!": "single",
    "#": "double",
    "$": "string",
}


def _check_type_suffixes(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`n% = 2` with n As Long: the character names another type than the declaration."""
    for i in range(len(toks) - 1):
        name_tok = toks[i]
        suffix_tok = toks[i + 1]
        suffix_type = _SUFFIX_TYPES.get(suffix_tok.raw_text)
        name = token_name(name_tok)
        if (
            not suffix_type
            or not name
            or suffix_tok.start != name_tok.end
            or _raw_at(toks, i - 1) == "."
        ):
            continue
        # `rs!Field` is a member, not a suffix.
        after = _at(toks, i + 2)
        if (
            after is not None
            and after.start == suffix_tok.end
            and (token_name(after) or after.kind is TokenKind.INTEGER_LITERAL)
        ):
            continue
        # `L1$:` alone at the start of its statement is a label, not the variable.
        if (
            i == 0
            and (len(toks) == 2 or (after is not None and after.kind is TokenKind.COLON))
            and _LEADING_COLON_RE.match(ctx.source, span.start + suffix_tok.end) is not None
        ):
            continue
        variable = _variable_named(ctx, proc_sym, name)
        if variable is None:
            # `n = F&(1, 2)` with F a Function As Double, and `W$(1)` with W one
            # with no As clause (XLIDE issue #1752, measured in Excel, Word,
            # PowerPoint and Access 16.0). `Left$` is VBA's own Left$ whatever Left
            # the project declares (issue #645).
            vba_dollar_function = suffix_tok.raw_text == "$" and resolve_runtime_function(f"{name}$") is not None
            returns_as = None if vba_dollar_function else _function_return_type_named(ctx, proc_sym, name)
            returns = normalize_type(returns_as)
            if returns and returns != suffix_type:
                ctx.push(
                    "typeSuffixMismatch",
                    f"'{name}{suffix_tok.raw_text}' says {suffix_type}, but the Function '{name}' returns "
                    f"{returns_as}. This is a VBE compile error: Type-declaration character does not match "
                    "declared data type.",
                    Span(span.start + name_tok.start, span.start + suffix_tok.end),
                )
            continue
        if variable.is_array:
            continue
        declared = normalize_type(variable.as_type)
        if declared is None and ctx.untyped_is_variant:
            declared = "variant"
        if not declared or declared == suffix_type:
            continue
        ctx.push(
            "typeSuffixMismatch",
            f"'{name}{suffix_tok.raw_text}' says {suffix_type}, but '{name}' is declared "
            f"{variable.as_type if variable.as_type is not None else 'Variant'}. This is a VBE "
            "compile error: Type-declaration character does not match declared data type.",
            Span(span.start + name_tok.start, span.start + suffix_tok.end),
        )


# The functions that take no named arguments: the ones VBA compiles as keywords.
_NO_NAMED_ARGUMENTS = frozenset(
    {
        "instr", "instrb", "len", "lenb", "strcomp", "abs", "int", "fix", "sgn",
        "cstr", "cint", "clng", "cdbl", "cbool", "cdate", "cvar", "cbyte", "ccur", "csng",
        "clnglng", "clngptr",
    }
)  # fmt: skip


def _check_named_arguments(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    for i in range(len(toks) - 1):
        name = token_name(toks[i])
        if (
            not name
            or name.lower() not in _NO_NAMED_ARGUMENTS
            or toks[i + 1].raw_text != "("
            or _raw_at(toks, i - 1) == "."
        ):
            continue
        # A project procedure of the same name takes named arguments like any other.
        binding = source_identifier_binding(
            ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.CALL
        )
        if binding.scope is not BareIdentifierResolutionScope.UNRESOLVED:
            continue
        depth = 0
        for j in range(i + 1, len(toks)):
            raw = toks[j].raw_text
            depth += 1 if raw == "(" else -1 if raw == ")" else 0
            if depth == 0:
                break
            if depth == 1 and raw == ":=":
                ctx.push(
                    "namedArgumentNotAllowed",
                    f"{name} takes its arguments by position only. This is a VBE compile error: "
                    "Syntax error.",
                    Span(span.start + toks[j - 1].start, span.start + toks[j].end),
                )
                break


def _mid_statement_open(toks: Sequence[VbaToken]) -> int | None:
    """The index of the `(` after a statement's Mid or MidB, with `$` or not; None
    for another statement."""
    head = token_text(_at(toks, 0))
    if head != "mid" and head != "midb":
        return None
    open_ = 2 if _raw_at(toks, 1) == "$" else 1
    return open_ if _raw_at(toks, open_) == "(" else None


def _check_mid_target(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`Mid$(S, 1, 1) = "x"` with S a Const."""
    open_ = _mid_statement_open(toks)
    if open_ is None:
        return
    target = _at(toks, open_ + 1)
    name = token_name(target) if target is not None else None
    if not name or _raw_at(toks, open_ + 2) != ",":
        return
    depth = 0
    for j in range(open_, len(toks)):
        raw = toks[j].raw_text
        depth += 1 if raw == "(" else -1 if raw == ")" else 0
        if depth == 0:
            if (
                _raw_at(toks, j + 1) == "="
                and target is not None
                and _is_constant_name(ctx, proc_sym, name)
            ):
                _variable_required(ctx, name, absolute_span(span, target))
            return


@dataclass(frozen=True, slots=True)
class _Operand:
    """A variable, an element of one or a field reached from one, by its declared type."""

    # What it holds; 'array' for a whole array.
    kind: _Category | Literal["array"]
    # The declared type as written, for a message.
    type_name: str
    # Known to hold an object reference: an Object, a Collection, a class of the
    # project, a variable declared As New.
    object: bool
    # What each element holds, for a whole array.
    element_kind: _Category | None = None
    # The module Type it is a value of, lowercased, when its fields are this
    # module's to read.
    type: str | None = None


@dataclass(frozen=True, slots=True)
class _TypeReading:
    kind: _Category | None
    type: str | None
    object: bool


def _type_of(ctx: _Context, written: str, owned: bool) -> _TypeReading:
    """What a declared type is, as category() reads a variable's, and whether it is
    known to be an object. A type name no scalar or Type claims is called a class
    there, and is one here only when known: a library's Enum, such as
    VbMsgBoxResult, is no object. `type` is its name, lowercased, unless it is
    qualified by another module, `Module2.T1`, or `owned` says the declaration is
    another module's, whose Types this module cannot read. Such a name that this
    module also gives a Type or Enum of its own is not known at all: Module2's Enum
    T1 is no Type, though this module's T1 is one."""
    dot = written.rfind(".")
    bare = js_trim(written[dot + 1 :])
    qualifier = None if dot < 0 else js_trim(written[:dot]).lower()
    lower = bare.lower()
    own_module = qualifier == ctx.symbols.module_name.lower()
    if (not owned if qualifier is None else not own_module) and lower in ctx.own_types:
        return _TypeReading(None, None, False)
    kind = _type_category(ctx, bare)
    object_ = kind == "object" or (
        kind == "class"
        and (
            (lower == "collection" and (qualifier is None or qualifier == "vba"))
            or (qualifier is None and lower in ctx.classes)
        )
    )
    type_ = normalize_type(bare) if own_module or (owned and qualifier is None) else None
    return _TypeReading(kind, type_, object_)


def _operand_of(ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken]) -> _Operand | None:
    """What `toks` name when they are exactly a variable, `s` or `s$`, an element of
    an array variable, `a(1)`, or a field of a module Type reached from one, `t.n`,
    `ts(1).t.o`. Anything else, an expression or a call, is None."""
    first = _at(toks, 0)
    name = token_name(first) if first is not None else None
    variable = (
        _variable_named(ctx, proc_sym, name)
        if name and first is not None and first.kind is not TokenKind.KEYWORD
        else None
    )
    if variable is None:
        return None
    owned = variable.module_name.lower() == ctx.symbols.module_name.lower()
    # No type and no type character: the module's DefType lines decide. A
    # ParamArray they would type is refused where it is declared, "ParamArray
    # must be declared as an array of Variant", and is read as one here.
    declared: str | None
    if variable.as_type is not None:
        declared = variable.as_type
    elif ctx.untyped_is_variant or variable.param_array:
        declared = "Variant"
    elif owned:
        declared = def_type_of(ctx.symbols, variable.name) or "Variant"
    else:
        declared = None
    # A type character glued to the name, `s$`. One that names another type than
    # the declaration is type-suffix-mismatch's.
    suffix = (
        _SUFFIX_TYPES.get(toks[1].raw_text) if len(toks) == 2 and toks[1].start == toks[0].end else None
    )
    if declared is None or (suffix is not None and suffix != normalize_type(declared)):
        return None

    def value(is_array: bool, written: str, fixed_length: bool, auto_instance: bool) -> _Operand | None:
        # A fixed-length String, `s As String * 3`, is a String.
        read = _TypeReading("string", None, False) if fixed_length else _type_of(ctx, written, owned)
        type_name = "String" if fixed_length else written
        if is_array:
            return _Operand("array", type_name, False, element_kind=read.kind, type=read.type)
        if read.kind is None:
            return None
        return _Operand(read.kind, type_name, read.object or auto_instance, type=read.type)

    fixed = variable.fixed_length is not None
    auto_instance = variable.is_auto_instantiated is True
    if len(toks) == 1 or suffix is not None:
        return value(variable.is_array is True, declared, fixed, auto_instance)
    # Inside a procedure, its own name followed by anything is not read: with
    # arguments, `Fo(1)` in `Function Fo(i As Long) As Object()`, it is a call,
    # not an element of its result; nor is a member, `Ft.o`, followed.
    if proc_sym is not None and variable.name.lower() == proc_sym.name.lower():
        return None
    close = match_paren_from(toks, 1) if variable.is_array and toks[1].raw_text == "(" else -1
    if close == len(toks) - 1:
        # `a()` with nothing between the parentheses is the whole array.
        return value(close == 2, declared, fixed, auto_instance)
    # The fields of a Type of another module are not known here, even where this
    # module has a Type of the same name.
    root = None if _type_of(ctx, declared, owned).type is None else variable_root(toks, 0, variable, ctx.types)
    steps = field_chain(toks, root, ctx.types) if root is not None else []
    last = steps[-1] if steps else None
    if (
        last is None
        or (last.close if last.close is not None else last.at) != len(toks) - 1
        or any(
            _type_of(ctx, step.field.type_name if step.field.type_name is not None else "Variant", True).type
            is None
            for step in steps[:-1]
        )
    ):
        return None
    # A field with no As is a Variant, whatever the DefType lines say.
    field = last.field
    whole = field.is_array and (last.open is None or last.close == last.open + 1)
    return value(
        whole,
        field.type_name if field.type_name is not None else "Variant",
        field.fixed_length is not None,
        False,
    )


def _type_holds_object(ctx: _Context, type_: str) -> bool | None:
    """Whether a value of the module Type holds an object at any depth, an array
    field counting as its elements: `oa(2) As Object` holds objects. None when a
    member's type is not known."""
    fields = ctx.types.get(type_)
    # Each Type is read once; one met again while it is being read, `x As A`
    # inside Type A, is unknown.
    if fields is None or type_ in ctx.holds_object:
        return ctx.holds_object.get(type_)
    ctx.holds_object[type_] = None
    result: bool | None = False
    for field in fields.values():
        read = (
            _TypeReading("string", None, False)
            if field.fixed_length is not None
            else _type_of(ctx, field.type_name if field.type_name is not None else "Variant", True)
        )
        nested = _type_holds_object(ctx, read.type) if read.kind == "udt" and read.type else None
        if read.object or nested is True:
            result = True
            break
        if read.kind is None or (read.kind == "class" and not read.object) or (read.kind == "udt" and nested is None):
            result = None
    ctx.holds_object[type_] = result
    return result


def _is_project_name(ctx: _Context, proc_sym: VbaSymbol | None, name: str) -> bool:
    """Whether a name the module can see takes the statement's place: `Sub
    Unload(a)` in it or a Public one in another module; another module's Private
    one is not seen. No name takes the Mid statement's: with `Function Mid(a, b)`
    or `Dim Mid As Variant`, `Mid(n, 1) = "x"` is still the statement."""
    binding = source_identifier_binding(
        ctx.symbols, proc_sym, ctx.project_visible_symbols, name, BareIdentifierContext.CALL
    )
    return binding.scope is not BareIdentifierResolutionScope.UNRESOLVED


def _top_level_parts(toks: Sequence[VbaToken], start: int, end: int) -> list[list[VbaToken]]:
    """The parts of `toks` from `start` to `end`, split at the commas outside parentheses."""
    parts: list[list[VbaToken]] = [[]]
    depth = 0
    for i in range(start, end):
        raw = toks[i].raw_text
        depth += 1 if raw == "(" else -1 if raw == ")" else 0
        if depth == 0 and raw == ",":
            parts.append([])
        else:
            parts[-1].append(toks[i])
    return parts


def _describe(operand: _Operand) -> str:
    return "an array" if operand.kind == "array" else f"declared As {operand.type_name}"


def _is_literal(tok: VbaToken | None) -> bool:
    return tok is not None and (
        tok.kind in _LITERAL_KINDS or token_text(tok) == "true" or token_text(tok) == "false"
    )


# The statement words this rule reads: Line Input, Mid, MidB, Load, Unload, Get and Put.
_OPERAND_STATEMENTS = frozenset({"line", "mid", "midb", "load", "unload", "get", "put"})


def _check_operand_types(
    ctx: _Context, proc_sym: VbaSymbol | None, toks: Sequence[VbaToken], span: Span
) -> None:
    """`Line Input #f, n` and `Mid(n, 1) = "x"` with n a Long, `Unload "x"`,
    `Put #f, , o` with o an object: an operand of a type the statement refuses
    (statement-operand-type)."""
    head = token_text(_at(toks, 0))
    if head not in _OPERAND_STATEMENTS:
        return
    end = next(
        (k for k, tok in enumerate(toks) if tok.kind is TokenKind.COLON or tok.kind is TokenKind.COMMENT), -1
    )
    stmt = toks if end < 0 else toks[:end]

    def report(operand: Sequence[VbaToken], message: str) -> None:
        ctx.push(
            "statementOperandType",
            message,
            Span(span.start + operand[0].start, span.start + operand[-1].end),
        )

    def display(operand: Sequence[VbaToken]) -> str:
        return "".join(tok.raw_text for tok in operand)

    def string_target(operand: Sequence[VbaToken], statement: str, verb: str, type_reported: bool) -> None:
        target = _operand_of(ctx, proc_sym, operand) if len(operand) > 0 else None
        if (
            target is not None
            and target.kind != "string"
            and target.kind != "variant"
            and not (type_reported and target.kind == "udt" and len(operand) == 1)
        ):
            report(
                operand,
                f"{statement} {verb} a String or a Variant, and '{display(operand)}' is "
                f"{_describe(target)}. This is a VBE compile error: Type mismatch.",
            )

    if head == "line" and token_text(_at(stmt, 1)) == "input" and _raw_at(stmt, 2) == "#":
        parts = _top_level_parts(stmt, 3, len(stmt))
        if len(parts) == 2:
            string_target(parts[1], "Line Input #", "reads a line into", False)
        return
    mid_open = _mid_statement_open(stmt)
    if mid_open is not None:
        close = match_paren_from(stmt, mid_open)
        if close < 0 or _raw_at(stmt, close + 1) != "=":
            return
        parts = _top_level_parts(stmt, mid_open + 1, close)
        if 2 <= len(parts) <= 3:
            # A Type variable as the target is udt-variant-coercion's, which reads
            # it as the Mid function's argument.
            string_target(parts[0], "The Mid statement", "writes into", True)
        # The value goes into a String, which a Type cannot (udt-value-mismatch).
        value = stmt[close + 2 :]
        value_read = _operand_of(ctx, proc_sym, value) if len(value) > 0 else None
        if value_read is not None and value_read.kind == "udt":
            _udt_mismatch(ctx, display(value), Span(span.start + value[0].start, span.start + value[-1].end))
        return
    if (head == "load" or head == "unload") and len(stmt) > 1 and not _is_project_name(ctx, proc_sym, stmt[0].raw_text):
        operand = stmt[1:]
        if operand[0].raw_text in (".", "!", "=", "(") and not (
            operand[0].raw_text == "(" and match_paren_from(operand, 0) == len(operand) - 1
        ):
            return
        # Grouping parentheses make a value of what they hold: `Unload (n)`.
        inner = operand[1:-1] if operand[0].raw_text == "(" else operand
        literal = (len(inner) == 1 and _is_literal(inner[0])) or (
            len(inner) == 2 and inner[0].raw_text == "-" and _is_literal(inner[1])
        )
        target = None if literal else _operand_of(ctx, proc_sym, inner)
        # A whole array is no object, even one of objects.
        if literal or (target is not None and target.kind not in ("variant", "object", "class")):
            word = "Load" if head == "load" else "Unload"
            what = "a literal" if literal or target is None else _describe(target)
            report(
                operand,
                f"{word} takes an object, such as a UserForm, and '{display(operand)}' is {what}. "
                "This is a VBE compile error: Type mismatch.",
            )
        return
    if (head == "get" or head == "put") and _raw_at(stmt, 1) == "#":
        parts = _top_level_parts(stmt, 2, len(stmt))
        if len(parts) != 3 or len(parts[2]) == 0:
            return
        operand = parts[2]
        word = "Get" if head == "get" else "Put"
        action = "read into" if head == "get" else "write"

        def message(what: str) -> str:
            return (
                f"{word} cannot {action} an object, and '{display(operand)}' is {what}. This is a VBE "
                "compile error: Can not Get or Put an object reference variable or a variable of "
                "user-defined type containing an object reference."
            )

        if head == "put" and len(operand) == 1 and token_text(operand[0]) == "nothing":
            report(operand, message("an object reference"))
            return
        target = _operand_of(ctx, proc_sym, operand)
        if target is None:
            return
        element_kind = target.element_kind if target.kind == "array" else target.kind
        if target.object:
            report(operand, message(_describe(target)))
        elif element_kind == "udt" and target.type and _type_holds_object(ctx, target.type):
            what = "an array of" if target.kind == "array" else "declared As"
            report(operand, message(f"{what} {target.type_name}, a user-defined type holding an object"))
