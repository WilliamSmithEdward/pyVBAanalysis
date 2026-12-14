"""Rule family: statement forms the VBE refuses while compiling (XLIDE issue #125).

Ported from xlide_vscode/src/analyzer/diagnostics/rules/statementForms.ts.

Measured in Excel 16.0 (build 20326, 2026-09-25):

- collection-operand: `x = c + 1` with c As New Collection -> "Argument not
  optional". A Collection's default member Item takes an index, so the bare
  variable has no value for the operator.
- sub-used-as-value: `x = Foo` where Foo is a Sub -> "Expected Function or
  variable".
- rem-after-then: `If x Then Rem note` -> "Syntax error". Rem starts a comment
  only at the start of a statement.
- rem-after-statement (issue #231): `x = 1 Rem note`, `Next Rem note`
  -> "Syntax error"; `Dim m As Long Rem note` at module level -> "Expected:
  end of statement". In a one-line If's Then or Else list it is a comment.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator, Mapping, Sequence
from collections.abc import Set as AbstractSet
from typing import Protocol, cast

from ...completion.member_access import (
    MemberCompletionContext,
    project_class_member_at,
    resolve_exact_member_completion,
)
from ...conditional import ConditionalActivityTracker
from ...flow.procedure_labels import statement_label_declarations, statement_label_references
from ...host.host_model import resolve_host_alias
from ...lexer.token_helpers import is_decimal_line_number
from ...lexer.token_kinds import TokenKind, VbaToken
from ...lexer.tokenize import tokenize_cached
from ...parser.nodes import (
    BodyNode,
    IfBlockNode,
    IfBranchKind,
    LeafStatementNode,
    ModuleNode,
    ProcedureNode,
    Span,
    StatementNode,
    is_leaf_statement,
)
from ...symbols.symbol_model import (
    ModuleSymbolKind,
    ModuleSymbols,
    VbaProcedureSignature,
    VbaSymbolKind,
)
from ...types.type_inference import (
    argumentless_host_default,
    effective_declared_value_type,
    object_holding_default,
    object_value_needs_index,
    procedure_symbol_for,
    type_environment_for,
)
from ...types.type_names import is_known_scalar_type, normalize_type
from ..callable_signatures import build_module_type_signatures
from ..context import PushFn
from ..walker import (
    active_module_members,
    bare_assignment_target,
    block_header_statements,
    first_executable_token_index,
    is_inactive_node,
    statement_and_branch_spans,
    statement_tokens,
    token_name,
    token_text,
    top_level_operator_index,
)
# Upstream exports these from assignments.ts for this rule (XLIDE #1666).
from .assignments import _late_bound_receiver, _member_assignment_target
from .expressions import is_parenless_argument_start

def _untyped_assignment_target(
    source: str,
    span: Span,
    toks: Sequence[VbaToken],
    first: int,
    env: Mapping[str, str],
    arrays: AbstractSet[str],
    local_array_types: Mapping[str, str | None],
    member_ctx: MemberCompletionContext,
) -> bool:
    """Whether the statement assigns to a member or an array element that takes
    any value at compile time: a member typed Variant (a host property, a project
    or UDT field, a setter's value), a member of a receiver that binds at run
    time, or an element of a Variant array, declared so or with no As clause. A
    scalar, enum or unknown target is not: those keep the reading they had
    (XLIDE #1666)."""
    member = _member_assignment_target(source, span)
    if member is not None:
        if _late_bound_receiver(source, member.member_span.end, member_ctx):
            return True
        resolved = resolve_exact_member_completion(source, member.member, member.member_span.end, member_ctx)
        type_ = (
            (
                resolved.write_type
                if resolved.write_type is not None
                else resolved.declared_type
                if resolved.declared_type is not None
                else resolved.returns
            )
            if resolved is not None and not resolved.is_array and not resolved.write_is_array
            else None
        )
        return type_ is not None and normalize_type(type_) == "variant"
    # `Dim a(1)` with no As clause and no DefType holds Variants too.
    element_name = _element_assignment_target(toks, first)
    element = element_name.lower() if element_name is not None else None
    if element is None:
        return False
    type_ = local_array_types.get(element) if element in local_array_types else env.get(element)
    return element in arrays and (type_ is None or normalize_type(type_) == "variant")


def _element_assignment_target(toks: Sequence[VbaToken], first: int) -> str | None:
    """The array element a statement assigns to, `a(0) = x`: a name, its balanced
    argument list and the statement's `=`. None for anything else."""
    i = first
    if token_text(_at(toks, i)) == "let":
        i += 1
    name = token_name(_at(toks, i))
    if not name or _raw_at(toks, i + 1) != "(":
        return None
    depth = 0
    for j in range(i + 1, len(toks)):
        raw = toks[j].raw_text
        if raw == "(":
            depth += 1
        if raw == ")":
            depth -= 1
            if depth == 0:
                return name if _raw_at(toks, j + 1) == "=" else None
    return None


_SCALAR_OPERATORS = frozenset({"=", "<", ">", "<=", ">=", "<>", "+", "-", "*", "/", "\\", "&", "^"})

# The type-declaration characters, which the lexer gives as a token of their own.
_TYPE_DECLARATION_CHARACTERS = frozenset({"%", "&", "^", "@", "!", "#", "$"})

# Excel's Sheets and Worksheets, whose default member is typed Object (issue #369).
_SHEETS_TYPES = frozenset({"excel.sheets", "excel.worksheets"})


class _HoldingDefault(Protocol):
    """objectHoldingDefault's `{ name, returns }`."""

    @property
    def name(self) -> str: ...

    @property
    def returns(self) -> str: ...


class _RequiredParam(Protocol):
    @property
    def optional(self) -> bool: ...

    @property
    def param_array(self) -> bool: ...


def _required(params: Sequence[_RequiredParam]) -> bool:
    return any(not p.optional and not p.param_array for p in params)


def _article(type_name: str) -> str:
    """`/^[aeiou]/i.test(typeName) ? 'an' : 'a'`."""
    return "an" if type_name[:1] != "" and type_name[0] in "aeiouAEIOU" else "a"


def check_statement_forms(
    source: str,
    mod: ModuleNode,
    symbols: ModuleSymbols,
    project_procedures: Mapping[str, Sequence[VbaProcedureSignature]] | None,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
    member_ctx: MemberCompletionContext | None = None,
) -> None:
    """Report Rem placement, Collection operands, Subs read as values, and bare module names."""
    if member_ctx is None:
        member_ctx = MemberCompletionContext()
    ctx = member_ctx
    _check_rem_placement(source, mod, activity, push)
    module_lower = symbols.module_name.lower()
    root_children = symbols.root.children or []
    # The project's other standard modules, and the names this module declares.
    other_modules = {
        type_.name.lower()
        for type_ in (ctx.project_class_members or [])
        if type_.kind == "standardModule" and type_.name.lower() != module_lower
    }
    own_names = {symbol.name.lower() for symbol in root_children}
    # An Enum of the module, unless a Function, Property Get or Declare of
    # the module shares its name: that one is read, and runs (issue #639,
    # measured in Excel 16.0). A variable or a Sub of the name does not.
    own_values = {
        symbol.name.lower()
        for symbol in root_children
        if symbol.kind
        in (VbaSymbolKind.FUNCTION, VbaSymbolKind.PROPERTY_GET, VbaSymbolKind.DECLARE)
    }
    own_enums = {
        symbol.name.lower()
        for symbol in root_children
        if symbol.kind is VbaSymbolKind.ENUM and symbol.name.lower() not in own_values
    }
    # Subs of this module, and of the project's standard modules, by name;
    # a name that is also a Function or a module-level variable anywhere is
    # not judged.
    subs: set[str] = set()
    not_subs: set[str] = set()
    for symbol in root_children:
        lower = symbol.name.lower()
        # A Declare Sub returns nothing either (issue #254).
        if symbol.kind is VbaSymbolKind.SUB or (
            symbol.kind is VbaSymbolKind.DECLARE and symbol.declare_kind == "Sub"
        ):
            subs.add(lower)
        elif symbol.kind is not VbaSymbolKind.TYPE:
            # A Type of the name gives the Sub no value either (issue #639).
            not_subs.add(lower)
    if project_procedures is not None:
        for key, signatures in project_procedures.items():
            for signature in signatures:
                (subs if signature.kind is VbaSymbolKind.SUB else not_subs).add(key.lower())
    # Functions and Property Gets that need an argument, by name: this
    # module's, and another module's Public one when it is the only one of
    # its name. Read bare, `Main = F` or `MsgBox F`, one is "Argument not
    # optional" (issues #645, #1803, measured in Excel 16.0).
    needs_argument: dict[str, str] = {}
    own_needs_argument: set[str] = set()
    own_public_function_names: set[str] = set()
    qualified_needs_argument: set[str] = set()
    own_is_project_class_cache: bool | None = None

    def own_is_project_class() -> bool:
        nonlocal own_is_project_class_cache
        if own_is_project_class_cache is None:
            own_is_project_class_cache = any(
                type_.kind == "class" and type_.name.lower() == module_lower
                for type_ in (ctx.project_class_members or [])
            )
        return own_is_project_class_cache

    own_signatures = build_module_type_signatures(symbols)
    for lower, own_signature in own_signatures.items():
        if own_signature.valued and _required(own_signature.params):
            needs_argument[lower] = module_lower
            own_needs_argument.add(lower)
            qualified_needs_argument.add(f"{module_lower}.{lower}")
    # Also inspect own AST symbols directly so a Property Let written after a
    # Property Get does not overwrite the Property Get's required-arg signature,
    # and Declare Functions with required parameters are included too.
    for symbol in root_children:
        lower = symbol.name.lower()
        if (
            symbol.kind is VbaSymbolKind.FUNCTION
            and (symbol.visibility.value if symbol.visibility is not None else None) != "Private"
        ):
            own_public_function_names.add(lower)
        own_sig = own_signatures.get(lower)
        is_property_get_with_required = symbol.kind is VbaSymbolKind.PROPERTY_GET and any(
            child.kind is VbaSymbolKind.PARAMETER and not child.optional and not child.param_array
            for child in (symbol.children or [])
        )
        is_declare_fn_with_required = (
            symbol.kind is VbaSymbolKind.DECLARE
            and symbol.declare_kind != "Sub"
            and own_sig is not None
            and _required(own_sig.params)
        )
        if is_property_get_with_required or is_declare_fn_with_required:
            needs_argument[lower] = module_lower
            own_needs_argument.add(lower)
            qualified_needs_argument.add(f"{module_lower}.{lower}")
    if project_procedures is not None:
        for key, signatures in project_procedures.items():
            if not signatures:
                continue
            key_lower = key.lower()
            for sig in signatures:
                if (
                    sig.kind is VbaSymbolKind.FUNCTION
                    and (sig.visibility.value if sig.visibility is not None else None) != "Private"
                    and sig.module_name.lower() != module_lower
                    and _required(sig.params)
                ):
                    qualified_needs_argument.add(f"{sig.module_name.lower()}.{key_lower}")
            only = signatures[0]
            if (
                len(signatures) == 1
                and key_lower not in own_signatures
                and key_lower not in own_names
                and only.kind is VbaSymbolKind.FUNCTION
                and (only.visibility.value if only.visibility is not None else None) != "Private"
                and only.module_name.lower() != module_lower
                and _required(only.params)
            ):
                needs_argument[key_lower] = only.module_name.lower()
    for member in active_module_members(mod, activity):
        if not isinstance(member, ProcedureNode):
            continue
        _check_procedure(
            source,
            member,
            symbols,
            ctx,
            activity,
            push,
            other_modules,
            own_names,
            own_enums,
            subs,
            not_subs,
            needs_argument,
            own_needs_argument,
            own_public_function_names,
            qualified_needs_argument,
            own_is_project_class,
        )


def _check_procedure(
    source: str,
    member: ProcedureNode,
    symbols: ModuleSymbols,
    member_ctx: MemberCompletionContext,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
    other_modules: set[str],
    own_names: set[str],
    own_enums: set[str],
    subs: set[str],
    not_subs: set[str],
    needs_argument: Mapping[str, str],
    own_needs_argument: AbstractSet[str],
    own_public_function_names: AbstractSet[str],
    qualified_needs_argument: AbstractSet[str],
    own_is_project_class: Callable[[], bool],
) -> None:
    env = type_environment_for(symbols, member)
    member_lower = member.name.lower()
    # An object whose default member needs an index: a Collection, or
    # Excel's Hyperlinks, Areas, Borders, Windows, Workbooks and Shapes
    # (issue #221, measured in Excel 16.0).
    needs_index: dict[str, bool] = {}

    def indexed(lower: str) -> bool:
        answer = needs_index.get(lower)
        if answer is None:
            type_ = env.get(lower)
            # A variable As Sheets or Worksheets too, though its default is
            # typed Object: `s = o` and `o & "x"` do not compile (issue #369).
            resolved = resolve_host_alias(type_, member_ctx.model) if type_ is not None else None
            sheets = (
                type_ is not None
                and (resolved.lower() if resolved is not None else "") in _SHEETS_TYPES
            )
            answer = type_ is not None and (
                sheets or bool(object_value_needs_index(type_, member_ctx))
            )
            needs_index[lower] = answer
        return answer

    def typed_value(lower: str) -> bool:
        type_ = normalize_type(member.return_type if lower == member_lower else env.get(lower))
        return type_ is not None and is_known_scalar_type(type_)

    locals_: set[str] = set()
    # Arrays, whose `x(1)` is an element: the procedure's, and the module's
    # that no local hides.
    arrays: set[str] = set()
    # A local array's own element type, DefType applied; None holds Variants. A
    # local hides the module's name, so env cannot say.
    local_array_types: dict[str, str | None] = {}
    proc_sym = procedure_symbol_for(symbols, member)
    for child in (proc_sym.children if proc_sym is not None else None) or []:
        locals_.add(child.name.lower())
        if child.is_array:
            arrays.add(child.name.lower())
            local_array_types[child.name.lower()] = effective_declared_value_type(symbols, child)
    for child in symbols.root.children or []:
        if child.is_array and child.name.lower() not in locals_:
            arrays.add(child.name.lower())

    def visit(stmt: LeafStatementNode) -> None:
        for span in statement_and_branch_spans(stmt):
            toks = statement_tokens(source, span)

            def at(i: int, span: Span = span, toks: list[VbaToken] = toks) -> Span:
                return Span(span.start + toks[i].start, span.start + toks[i].end)

            target = bare_assignment_target(source, span)
            target_name = target[0] if target is not None else None
            # A Set's `=` is the assignment too: `Set c = New Collection` is no
            # operand, and neither is `Set cols(1) = c`, whose target is
            # indexed (issue #140).
            first = first_executable_token_index(toks)
            # `Foo` or `Call Foo` from another module, where a module is
            # named Foo: the name means the module before its Sub (issue
            # #369, measured in Excel 16.0). `Foo.Foo` compiles.
            # A line label is its own namespace: `Foo:`, `GoTo Foo` and
            # `Resume Foo` compile beside a module Foo (issue #403).
            labels = {label.span.start for label in statement_label_declarations(source, span)}
            labels.update(label.span.start for label in statement_label_references(source, span))

            def is_label(i: int, span: Span = span, toks: list[VbaToken] = toks) -> bool:
                return 0 <= i < len(toks) and (span.start + toks[i].start) in labels

            callee = first + 1 if token_text(_at(toks, first)) == "call" else first
            callee_token = _at(toks, callee)
            callee_raw = (
                token_name(callee_token) if target is None and not is_label(callee) else None
            )
            callee_name = callee_raw.lower() if callee_raw is not None else None
            if (
                callee_name
                and callee_token is not None
                and _raw_at(toks, callee + 1) != "."
                and _raw_at(toks, callee + 1) != "="
                and callee_name in other_modules
                and callee_name not in locals_
                and callee_name not in own_names
            ):
                raw = callee_token.raw_text
                push(
                    "malformedStatement",
                    f"'{raw}' names a module of this project before any procedure in it, so it "
                    f"cannot be called bare from another module; write {raw}.{raw}. This is a VBE "
                    "compile error: Expected variable or procedure, not module.",
                    at(callee),
                )
            # `Range("A1").Value = c`, `k.w = c`, `a(0) = c`: an assignment to a
            # member or an element that holds a Variant, or whose receiver binds
            # at run time, takes any value, and fails as it runs. Its `=` is the
            # assignment, no comparison. Measured in Excel, Word, PowerPoint and
            # Access 16.0 (XLIDE #1666): a Collection into a Variant host
            # property, a class's Variant field, a Variant array's element or a
            # late-bound receiver compiles; into a scalar target it is "Argument
            # not optional", which the comparison reading below still reports.
            set_statement = token_text(_at(toks, first)) == "set"

            # Only a statement that reads such an object needs the target read.
            def reads_indexed_or_holding_object(toks: list[VbaToken] = toks) -> bool:
                for tok in toks:
                    tok_name = token_name(tok)
                    lower = tok_name.lower() if tok_name else None
                    if lower is not None and lower in env and (
                        indexed(lower) or object_holding_default(env.get(lower), member_ctx) is not None
                    ):
                        return True
                return False

            untyped_target = (
                target is None
                and not set_statement
                and reads_indexed_or_holding_object()
                and _untyped_assignment_target(
                    source, span, toks, first, env, arrays, local_array_types, member_ctx
                )
            )
            assigns = target is not None or set_statement or untyped_target
            if untyped_target:
                eq = first + top_level_operator_index(toks[first:], "=")
            else:
                eq = _find_index(toks, lambda tok: tok.raw_text == "=") if assigns else -1
            # A one-line If is judged as its condition here; each branch is its
            # own span with its own assignment (issue #140: `If c Is Nothing
            # Then Set c = New Collection`).
            then = (
                _find_index(toks, lambda tok: token_text(tok) == "then")
                if token_text(_at(toks, first)) == "if"
                and isinstance(stmt, StatementNode)
                and stmt.single_line_if_branches is not None
                else -1
            )
            limit = then if then > 0 else len(toks)
            head = token_text(_at(toks, first))
            raw_eq = (
                -1
                if head in _COMPARING_OR_LOOP_HEADS
                else top_level_operator_index(toks[first:limit], "=")
            )
            stmt_assign_eq = (
                first + raw_eq
                if raw_eq >= 0 and _is_assignment_equals(toks, first, first + raw_eq)
                else -1
            )
            paren_depth = 0
            for i in range(limit):
                tok = toks[i]
                raw = tok.raw_text
                if raw == "(":
                    paren_depth += 1
                    continue
                if raw == ")":
                    paren_depth = max(0, paren_depth - 1)
                    continue
                name = token_name(tok)
                in_expr = name is not None and _is_expression_value_at(
                    toks, i, head, stmt_assign_eq, callee, paren_depth
                )
                # `x = c.DoIt()` or `MsgBox c.DoIt` with DoIt a Sub of c's class (issues #369, #1803).
                # After AddressOf it is addressof-misuse's (issue #299); Set RHS is propertyUse's.
                if (
                    name
                    and in_expr
                    and not (set_statement and stmt_assign_eq >= 0 and i > stmt_assign_eq)
                    and _raw_at(toks, i - 1) == "."
                    and _raw_at(toks, i + 1) != "."
                    and token_text(_at(toks, i - 3)) != "addressof"
                ):
                    found = project_class_member_at(
                        source, span.start + toks[i - 1].end, name, member_ctx
                    )
                    if found is not None and found.sub:
                        push(
                            "subUsedAsValue",
                            f"'{name}' is a Sub of the class, which returns nothing, so it cannot be "
                            "used as a value. This is a VBE compile error: Expected Function or "
                            "variable.",
                            at(i),
                        )
                        continue
                # `Main = F`, `MsgBox F`, `Debug.Print F`, `If F = "" Then`,
                # `Module1.F`, and `Me.F` with F a Function/Property Get that
                # needs an argument (issues #645, #1803).
                bare_lower = name.lower() if name is not None else None
                is_dotted = _raw_at(toks, i - 1) == "."
                is_chained_dot = _raw_at(toks, i - 3) == "."
                qualifier_raw = token_name(_at(toks, i - 2)) if is_dotted else None
                qualifier = qualifier_raw.lower() if qualifier_raw is not None else None
                # `F#(1, 2)` calls F: the type-declaration character stands between
                # the name and its arguments (XLIDE issue #1752).
                suffixed_call = (
                    (_raw_at(toks, i + 1) or "") in _TYPE_DECLARATION_CHARACTERS
                    and toks[i + 1].start == toks[i].end
                    and _raw_at(toks, i + 2) == "("
                )
                next_tok = _at(toks, i + 1)
                bare_argument_start = (
                    next_tok is not None
                    and is_parenless_argument_start(next_tok)
                    and token_text(next_tok) not in _CLAUSE_END_KEYWORDS
                    and next_tok.start > toks[i].end
                )
                matches_bare_needs_arg = (
                    not is_dotted
                    and bare_lower is not None
                    and bare_lower in needs_argument
                    and bare_lower not in locals_
                    and (bare_lower in own_needs_argument or bare_lower not in env)
                    and bare_lower != member_lower
                )
                matches_qualified_needs_arg = (
                    is_dotted
                    and not is_chained_dot
                    and qualifier is not None
                    and bare_lower is not None
                    and f"{qualifier}.{bare_lower}" in qualified_needs_argument
                    and qualifier not in locals_
                    and qualifier not in env
                )
                matches_me_needs_arg = (
                    is_dotted
                    and not is_chained_dot
                    and qualifier == "me"
                    and bare_lower is not None
                    and symbols.module_kind is not ModuleSymbolKind.STANDARD
                    and bare_lower in own_needs_argument
                    and not (bare_lower in own_public_function_names and own_is_project_class())
                )
                if (
                    name
                    and in_expr
                    and (matches_bare_needs_arg or matches_qualified_needs_arg or matches_me_needs_arg)
                    and not suffixed_call
                    and (_raw_at(toks, i + 1) or "") not in ("(", ".", "!", ":=")
                    # `n = Twice 3` gives its argument outside parentheses, a Syntax
                    # error that expression-call-requires-parens reports (XLIDE #1726).
                    and not bare_argument_start
                    and not is_label(i)
                ):
                    push(
                        "argumentCount",
                        f"'{name}' needs an argument, and is read here with none. This is a VBE "
                        "compile error: Argument not optional.",
                        at(i),
                    )
                    continue
                if (
                    not name
                    or _raw_at(toks, i - 1) == "."
                    or _raw_at(toks, i - 1) == "!"
                    or _raw_at(toks, i + 1) == ":="
                    or i == eq - 1
                ):
                    continue
                # `Main = Foo()` reads the module Foo too (issue #369).
                name_lower = name.lower()
                if (
                    i != callee
                    and _raw_at(toks, i + 1) != "."
                    and name_lower in other_modules
                    and name_lower not in locals_
                    and name_lower not in own_names
                    and not is_label(i)
                ):
                    push(
                        "malformedStatement",
                        f"'{name}' names a module of this project before any procedure in it, so it "
                        f"cannot be used bare from another module; write {name}.{name}. This is a "
                        "VBE compile error: Expected variable or procedure, not module.",
                        at(i),
                    )
                    continue
                # `Main = E` reads an Enum type as a value (issue #436, measured
                # in Excel 16.0).
                # So does TypeName(E) (issue #639).
                type_name_argument = (
                    token_text(_at(toks, i - 2)) == "typename"
                    and _raw_at(toks, i - 1) == "("
                    and _raw_at(toks, i + 1) == ")"
                )
                if (
                    (
                        (target is not None and i == eq + 1 and len(toks) == eq + 2)
                        or type_name_argument
                    )
                    and name_lower in own_enums
                    and name_lower not in locals_
                ):
                    push(
                        "malformedStatement",
                        f"'{name}' names an Enum type, which has no value; name one of its members, "
                        f"as in {name}.Member. This is a VBE compile error: Expected variable or "
                        "procedure, not enum type.",
                        at(i),
                    )
                    continue
                # `AddressOf TimerProc` takes the procedure's address, not its value.
                if token_text(_at(toks, i - 1)) == "addressof":
                    continue
                lower = name.lower()
                # `CStr(x)`, `Len(x)`: the whole argument of either (issue #438,
                # measured in Word 16.0).
                value_call = (
                    next((fn for fn in ("cstr", "len") if fn == token_text(_at(toks, i - 2))), None)
                    if _raw_at(toks, i - 1) == "("
                    and _raw_at(toks, i + 1) == ")"
                    and _raw_at(toks, i - 3) != "."
                    else None
                )
                # `x(1)` where no default member on the way takes an argument:
                # a Word Document's Name, a Range's Text (issue #438).
                if (
                    _raw_at(toks, i + 1) == "("
                    and _raw_at(toks, i - 1) != "."
                    and lower in env
                    and lower not in arrays
                ):
                    through = argumentless_host_default(env.get(lower), member_ctx)
                    if through:
                        type_name = env[lower]
                        push(
                            "argumentCount",
                            f"'{name}' is {_article(type_name)} {type_name}, whose default member "
                            f"{through} takes no argument. This is a VBE compile error: Wrong number "
                            "of arguments or invalid property assignment.",
                            at(i),
                        )
                        continue
                # `"x" & rst!Field1` reads a Field, not the Recordset (XLIDE issue #1743).
                member_after = _raw_at(toks, i + 1) in ("(", ".", "!")
                if not member_after and indexed(lower):
                    type_name = env[lower]
                    # A Collection's is builtin-arguments' (issue #242).
                    if value_call and normalize_type(type_name) != "collection":
                        push(
                            "collectionOperand",
                            f"'{name}' is {_article(type_name)} {type_name}: its default member Item "
                            f"needs an index, so {toks[i - 2].raw_text} has no value to take. This is "
                            "a VBE compile error: Argument not optional.",
                            at(i),
                        )
                        continue
                    previous = None if i - 1 == eq else _at(toks, i - 1)
                    operator = _scalar_operator(_at(toks, i + 1), previous)
                    if operator is not None:
                        push(
                            "collectionOperand",
                            f"'{name}' is {_article(type_name)} {type_name}: its default member Item "
                            f"needs an index, so '{operator.raw_text}' has no value to work on. This "
                            "is a VBE compile error: Argument not optional.",
                            at(i),
                        )
                        continue
                    # `s = c` with s a String: the whole value of a Let into a
                    # typed value (issue #221).
                    if (
                        target_name is not None
                        and i == eq + 1
                        and len(toks) == eq + 2
                        and typed_value(target_name.lower())
                    ):
                        push(
                            "collectionOperand",
                            f"'{name}' is {_article(type_name)} {type_name}: its default member Item "
                            f"needs an index, so it has no value for '{target_name}' to take. This is "
                            "a VBE compile error: Argument not optional.",
                            at(i),
                        )
                        continue
                # `x + 1` and `s = x` on a Word Paragraph, whose default member
                # Range holds an object (issue #462, measured in Word 16.0).
                holding = (
                    cast(
                        "_HoldingDefault | None", object_holding_default(env.get(lower), member_ctx)
                    )
                    if not member_after and lower in env
                    else None
                )
                if holding:
                    type_name = env[lower]
                    previous = None if i - 1 == eq else _at(toks, i - 1)
                    operator = _scalar_operator(_at(toks, i + 1), previous)
                    into_typed = (
                        operator is None
                        and target_name is not None
                        and i == eq + 1
                        and len(toks) == eq + 2
                        and typed_value(target_name.lower())
                    )
                    if value_call:
                        error = (
                            "Variable required - can't assign to this expression"
                            if value_call == "len"
                            else "Type mismatch"
                        )
                        push(
                            "collectionOperand",
                            f"'{name}' is {_article(type_name)} {type_name}: its default member "
                            f"{holding.name} holds an object ({holding.returns}), so "
                            f"{toks[i - 2].raw_text} has no value to take. This is a VBE compile "
                            f"error: {error}.",
                            at(i),
                        )
                        continue
                    if operator is not None or into_typed:
                        what = (
                            f"'{operator.raw_text}' has no value to work on"
                            if operator is not None
                            else f"it has no value for '{target_name}' to take"
                        )
                        push(
                            "collectionOperand",
                            f"'{name}' is {_article(type_name)} {type_name}: its default member "
                            f"{holding.name} holds an object ({holding.returns}), so {what}. This is "
                            "a VBE compile error: Type mismatch.",
                            at(i),
                        )
                        continue
                if (
                    in_expr
                    and not bare_argument_start
                    and lower in subs
                    and lower not in not_subs
                    and lower not in locals_
                    and lower not in env
                    and not is_label(i)
                ):
                    push(
                        "subUsedAsValue",
                        f"'{name}' is a Sub, which returns nothing, so it cannot be used as a value. "
                        "This is a VBE compile error: Expected Function or variable.",
                        at(i),
                    )

    _visit_statements_and_all_headers(source, member.body, visit, activity)


_COMPARING_OR_LOOP_HEADS: frozenset[str] = frozenset(
    {"if", "elseif", "do", "loop", "while", "select", "case", "for"}
)

_NON_VALUE_STATEMENT_HEADS: frozenset[str] = frozenset(
    {
        "dim", "static", "const", "private", "public", "global", "friend",
        "option", "implements", "exit", "end", "goto", "gosub", "resume",
        "erase", "next", "declare", "type", "enum", "event",
        "defbool", "defbyte", "defint", "deflng", "defcur", "defsng",
        "defdbl", "defdec", "defdate", "defstr", "defobj", "defvar",
        "deflnglng", "deflngptr",
    }
)  # fmt: skip

# Clause-delimiting keywords that terminate a bare expression rather than starting a parenless argument.
_CLAUSE_END_KEYWORDS: frozenset[str] = frozenset(
    {"then", "else", "to", "step", "like", "as", "in", "until", "while"}
)

_NON_EXPRESSION_PREV_KEYWORDS: frozenset[str] = frozenset(
    {"as", "new", "addressof", "goto", "gosub", "resume", "#"}
)


def _is_assignment_equals(toks: Sequence[VbaToken], first: int, eq: int) -> bool:
    """Whether a top-level `=` at `eq` separates an assignment LHS from its RHS
    (such as `x =`, `Set x =`, `a(0) =`, `obj.Prop =`, `.Prop =`), as opposed to
    a comparison `=` inside a call statement argument (`MsgBox F = ""`)."""
    head = token_text(_at(toks, first))
    k = first + 1 if head in ("set", "let") else first
    if k >= eq:
        return False
    if _raw_at(toks, k) == ".":
        k += 1
    if k >= eq or not token_name(_at(toks, k)):
        return False
    while k < eq:
        if not token_name(_at(toks, k)):
            return False
        k += 1
        while k < eq and _raw_at(toks, k) == "(":
            depth = 1
            k += 1
            while k < eq and depth > 0:
                if toks[k].raw_text == "(":
                    depth += 1
                elif toks[k].raw_text == ")":
                    depth -= 1
                k += 1
            if depth != 0:
                return False
        if k == eq:
            return True
        if _raw_at(toks, k) not in (".", "!"):
            return False
        k += 1
    return False


def _is_expression_value_at(
    toks: Sequence[VbaToken],
    i: int,
    head: str,
    stmt_assign_eq: int,
    callee: int,
    paren_depth: int,
) -> bool:
    """Whether token `i` sits in an expression/value position (not a declaration,
    assignment target at depth 0, statement-level call head, type/label/AddressOf
    target, or loop variable)."""
    if head in _NON_VALUE_STATEMENT_HEADS:
        return False
    if stmt_assign_eq >= 0 and i <= stmt_assign_eq and paren_depth == 0:
        return False
    prev = token_text(_at(toks, i - 1))
    if prev in _NON_EXPRESSION_PREV_KEYWORDS:
        return False
    if _raw_at(toks, i - 1) == ".":
        before_qual = token_text(_at(toks, i - 3))
        if before_qual in ("addressof", "as", "new"):
            return False
    if stmt_assign_eq < 0 and paren_depth == 0:
        if _is_statement_head_chain(toks, callee, i):
            return False
        if head == "redim":
            return False
        if head == "for" and prev in ("for", "each"):
            return False
        if head == "open" and prev in ("for", "access", "lock"):
            return False
    return True


def _is_statement_head_chain(toks: Sequence[VbaToken], callee: int, target_index: int) -> bool:
    """Whether token `target_index` is the callee or a member in the statement-head
    call chain starting at `callee` (e.g. `Foo`, `c.DoWork`, `c.Self.S`,
    `c.At(1).F`, `.Self.F`). A whitespace-separated `.Member` after the head
    (such as `c.S .Self` or `MsgBox .F`) is an argument expression, not part of
    the head chain."""
    k = callee
    if _raw_at(toks, k) == ".":
        k += 1
    while k <= target_index:
        if not token_name(_at(toks, k)):
            return False
        if k == target_index:
            return True
        k += 1
        while k < target_index and _raw_at(toks, k) == "(":
            depth = 1
            k += 1
            while k < target_index and depth > 0:
                if toks[k].raw_text == "(":
                    depth += 1
                elif toks[k].raw_text == ")":
                    depth -= 1
                k += 1
            if depth != 0:
                return False
        if _raw_at(toks, k) not in (".", "!") or toks[k].start > toks[k - 1].end:
            return False
        k += 1
    return False


def _visit_statements_and_all_headers(
    source: str,
    body: Sequence[BodyNode],
    visit: Callable[[LeafStatementNode], None],
    activity: ConditionalActivityTracker | None = None,
) -> None:
    """Visits every leaf statement plus all block headers, including If/ElseIf
    branch conditions (which sit on IfBlockNode.branches rather than node.body).
    Uses an explicit stack to avoid Python recursion limits."""
    stack: list[
        Iterator[BodyNode] | StatementNode | tuple[StatementNode | None, Sequence[BodyNode]]
    ] = [iter(body)]
    while stack:
        top = stack[-1]
        if isinstance(top, StatementNode):
            stack.pop()
            visit(top)
            continue
        if isinstance(top, tuple):
            header_stmt, branch_body = top
            stack.pop()
            if header_stmt is not None:
                visit(header_stmt)
            stack.append(iter(branch_body))
            continue
        for node in top:
            if is_inactive_node(activity, node):
                continue
            if is_leaf_statement(node):
                visit(node)
                continue
            if isinstance(node, IfBlockNode):
                for branch in reversed(node.branches):
                    header_stmt = (
                        StatementNode(
                            span=branch.header_span,
                            raw=source[branch.header_span.start : branch.header_span.end],
                        )
                        if branch.branch_kind is not IfBranchKind.ELSE
                        else None
                    )
                    stack.append((header_stmt, branch.body))
                break
            child = getattr(node, "body", None)
            if isinstance(child, list):
                before, after = block_header_statements(source, node)
                if before is not None:
                    visit(before)
                if after is not None:
                    stack.append(after)
                stack.append(iter(child))
                break
        else:
            stack.pop()


def _scalar_operator(following: VbaToken | None, previous: VbaToken | None) -> VbaToken | None:
    """`[toks[i + 1], previous].find(...)`: the first that is a scalar operator or Mod."""
    for candidate in (following, previous):
        if candidate is not None and (
            (candidate.kind is TokenKind.OPERATOR and candidate.raw_text in _SCALAR_OPERATORS)
            or token_text(candidate) == "mod"
        ):
            return candidate
    return None


_REM_COMMENT = re.compile(r"^rem\b", re.IGNORECASE | re.ASCII)


def _check_rem_placement(
    source: str,
    mod: ModuleNode,
    activity: ConditionalActivityTracker | None,
    push: PushFn,
) -> None:
    """Rules: rem-after-then and rem-after-statement (issues #125 and #231,
    measured in Excel 16.0). A Rem comment stands at the start of a statement,
    after a line number or a label, after a block Else, or after a statement
    in a one-line If's Then or Else list; it may swallow that If's Else. Right
    after Then, and after any other statement, it is a compile error: "Syntax
    error" in a procedure, "Expected: end of statement" at module level and on
    a procedure's own line. The lexer makes it a comment wherever it stands,
    so its words are never read as code; this judges where it stands."""
    # Procedure bodies, from the end of the header line to the End line.
    bodies: list[Span] = []
    for member in mod.members:
        if isinstance(member, ProcedureNode):
            line_end = source.find("\n", member.span.start)
            bodies.append(Span(member.span.end if line_end < 0 else line_end, member.span.end))

    def in_body(offset: int) -> bool:
        return any(offset > body.start and offset <= body.end for body in bodies)

    segment: list[VbaToken] = []
    one_line_if = False

    def judge(ended_by_colon: bool) -> None:
        nonlocal segment, one_line_if
        toks = segment
        segment = []
        if len(toks) == 0 or toks[0].kind is TokenKind.DIRECTIVE:
            return
        last = toks[-1]
        rem = (
            last if last.kind is TokenKind.COMMENT and _REM_COMMENT.search(last.raw_text) else None
        )
        head = 1 if is_decimal_line_number(toks[0]) else 0
        opener = token_text(_at(toks, head))
        then = (
            _find_index(toks, lambda tok: token_text(tok) == "then")
            if opener == "if" or opener == "elseif"
            else -1
        )
        # The lexer leaves a Rem right after Then a word, so an If stays a
        # one-line If: `If x Then Rem note`, and `ElseIf x Then Rem note`.
        word = _at(toks, then + 1) if then > head else None
        if (
            word is not None
            and token_text(word) == "rem"
            and not (activity is not None and activity.is_inactive(Span(word.start, word.end)))
        ):
            push(
                "remAfterThen",
                "'Rem' cannot follow 'Then' on one line: a Rem comment starts only at the start "
                "of a statement. This is a VBE compile error: Syntax error.",
                _rem_word(word),
            )
        if not one_line_if and opener == "if":
            if then > head and then < len(toks) - 1:
                one_line_if = True
                return
            # `If x Then:` opens a one-line If too.
            one_line_if = then > head and ended_by_colon
        if rem is None or one_line_if or len(toks) - 1 == head:
            return
        if len(toks) - 1 == head + 1 and token_text(toks[head]) == "else":
            return
        if activity is not None and activity.is_inactive(Span(rem.start, rem.end)):
            return
        error = "Syntax error" if in_body(rem.start) else "Expected: end of statement"
        push(
            "remAfterStatement",
            "'Rem' starts a comment only at the start of a statement, after a line number, a "
            "label or Else, or in a one-line If. Put a colon before it, or use an apostrophe. "
            f"This is a VBE compile error: {error}.",
            _rem_word(rem),
        )

    for token in tokenize_cached(source):
        if token.kind is TokenKind.NEWLINE or token.kind is TokenKind.COLON:
            judge(token.kind is TokenKind.COLON)
            if token.kind is TokenKind.NEWLINE:
                one_line_if = False
            continue
        segment.append(token)
    judge(False)


def _rem_word(token: VbaToken) -> Span:
    """The word Rem itself, not the comment it starts."""
    return Span(token.start, token.start + 3)


def _find_index(toks: Sequence[VbaToken], predicate: Callable[[VbaToken], bool]) -> int:
    """Array.prototype.findIndex: the first token the predicate accepts, or -1."""
    for k, tok in enumerate(toks):
        if predicate(tok):
            return k
    return -1


def _at(toks: Sequence[VbaToken], i: int) -> VbaToken | None:
    """`toks[i]` as JavaScript reads it: undefined (None) outside the list."""
    return toks[i] if 0 <= i < len(toks) else None


def _raw_at(toks: Sequence[VbaToken], i: int) -> str | None:
    """`toks[i]?.rawText`."""
    tok = _at(toks, i)
    return tok.raw_text if tok is not None else None
