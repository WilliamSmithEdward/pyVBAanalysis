"""VBA symbol model (Project-Wide Symbol Graph).

Ported from xlide_vscode/src/analyzer/symbols/symbolModel.ts. A thin, host-agnostic
projection of the parser AST into named declarations with scope and span info.

The XLIDE model carries an inline `doc` (XML `'''` documentation) on symbols and
signatures; that is editor-only (hover) per agent.md Risk 7 and no diagnostic rule
reads it, so it is intentionally omitted from this port.
"""

from __future__ import annotations

import enum
import re
from collections.abc import Mapping
from dataclasses import dataclass, field, replace

from ..parser.nodes import Span


class ModuleSymbolKind(str, enum.Enum):
    """The workbook-project role of a module (MS-VBAL 4.2 plus host kinds)."""

    STANDARD = "standard"
    CLASS = "class"
    DOCUMENT = "document"
    USERFORM = "userform"


class VbaSymbolKind(str, enum.Enum):
    """Every kind of named symbol the index can produce."""

    MODULE = "module"
    SUB = "sub"
    FUNCTION = "function"
    PROPERTY_GET = "propertyGet"
    PROPERTY_LET = "propertyLet"
    PROPERTY_SET = "propertySet"
    PARAMETER = "parameter"
    LOCAL_VARIABLE = "localVariable"
    MODULE_VARIABLE = "moduleVariable"
    CONSTANT = "constant"
    ENUM = "enum"
    ENUM_MEMBER = "enumMember"
    TYPE = "type"
    TYPE_FIELD = "typeField"
    EVENT = "event"
    DECLARE = "declare"


class SymbolVisibility(str, enum.Enum):
    """Declaration visibility (MS-VBAL 5.2.3.1 / 5.3.1.1)."""

    PUBLIC = "Public"
    PRIVATE = "Private"
    FRIEND = "Friend"
    GLOBAL = "Global"
    DIM = "Dim"
    STATIC = "Static"


class VbaProjectTypeKind(str, enum.Enum):
    """Project-defined type-name categories visible in As type positions."""

    CLASS = "class"
    DOCUMENT = "document"
    USERFORM = "userform"
    ENUM = "enum"
    USER_TYPE = "userType"


@dataclass(frozen=True, slots=True)
class VbaSymbolAttribute:
    """Exported VBA attribute attached to a module or member declaration."""

    name: str
    value_raw: str
    name_span: Span
    full_span: Span
    # Member target before the dot in `Attribute Value.VB_UserMemId = 0`.
    target_name: str | None = None


@dataclass(slots=True)
class VbaSymbol:
    """A single named declaration discovered in a module."""

    name: str
    kind: VbaSymbolKind
    # Span of the declared identifier (selection range for go-to-def).
    name_span: Span
    # Full span of the declaration.
    full_span: Span
    # Owning module's name (VB component name).
    module_name: str
    container_name: str | None = None
    visibility: SymbolVisibility | None = None
    as_type: str | None = None
    fixed_length: str | None = None
    default_raw: str | None = None
    optional: bool | None = None
    param_array: bool | None = None
    by_val: bool | None = None
    by_ref: bool | None = None
    is_array: bool | None = None
    # Declared `As New`. VBA instantiates such a variable on ANY access, even after
    # `Set x = Nothing`, so it can never be Nothing when a member is touched.
    is_auto_instantiated: bool | None = None
    array_bounds: str | None = None
    # External Declare statements are Function or Sub callables.
    declare_kind: str | None = None
    ptr_safe: bool | None = None
    lib_name: str | None = None
    alias_name: str | None = None
    children: list[VbaSymbol] | None = None
    attributes: list[VbaSymbolAttribute] | None = None


@dataclass(slots=True)
class VbaProcedureParam:
    """Parameter shape used by project-wide callable signature diagnostics."""

    name: str
    optional: bool
    param_array: bool
    is_array: bool
    type_: str | None = None
    default_raw: str | None = None
    by_val: bool | None = None
    by_ref: bool | None = None


@dataclass(slots=True)
class VbaProcedureSignature:
    """Exported callable signature collected from the project symbol graph."""

    name: str
    module_name: str
    kind: VbaSymbolKind  # only SUB or FUNCTION
    params: list[VbaProcedureParam] = field(default_factory=list)
    return_type: str | None = None
    signature: str | None = None
    visibility: SymbolVisibility | None = None
    external: bool | None = None
    ptr_safe: bool | None = None
    lib_name: str | None = None
    alias_name: str | None = None


@dataclass(slots=True)
class VbaProjectTypeName:
    """A project-defined type name visible to a module."""

    name: str
    kind: VbaProjectTypeKind
    module_name: str
    name_span: Span | None = None
    full_span: Span | None = None
    visibility: SymbolVisibility | None = None


@dataclass(frozen=True, slots=True)
class VbaProjectClassMemberDefinition:
    """Source declaration location for a project object member."""

    module_name: str
    name_span: Span
    full_span: Span


@dataclass(slots=True)
class VbaProjectClassMember:
    """A source-declared member of a project object module or user-defined Type."""

    name: str
    kind: str  # "property" | "method" | "event"
    module_name: str
    returns: str | None = None
    signature: str | None = None
    writable: bool | None = None
    write_type: str | None = None
    write_is_array: bool | None = None
    # A field of a user-defined type that holds an array: its type is the
    # element's (XLIDE issue #417).
    is_array: bool | None = None
    visibility: SymbolVisibility | None = None
    definitions: list[VbaProjectClassMemberDefinition] | None = None
    default_member: bool | None = None
    # Which setters the property declares. `h.Item = x` compiles only with a
    # Property Let and `Set h.Item = x` only with a Property Set (XLIDE issue #107,
    # measured in Excel 16.0: the other pairing is "Invalid use of property").
    let_accessor: bool | None = None
    set_accessor: bool | None = None
    # A method declared as a Sub, which returns no value (XLIDE issue #369).
    sub: bool | None = None
    # What the class's own code shows the member always gives (XLIDE issue
    # #414): "nothing" for an object field it never assigns or a Function it
    # only sets to Nothing, "empty" for a Variant field it never assigns,
    # "scalar" for a Get that only returns one literal.
    known_value: str | None = None
    # The parameters each procedure of the member declares, ByVal and ByRef
    # kept, by procedure kind ("sub", "function", "propertyGet", "propertyLet",
    # "propertySet"): an implementation must pass each as the interface does
    # (XLIDE issue #291). None for a variable.
    procedure_params: dict[str, list[VbaProcedureParam]] | None = None
    # An event's parameters, each typed as VBA types it: its As clause or type
    # character, else the declaring module's DefType (XLIDE issue #1493).
    # `signature` keeps the event as written.
    event_params: list[VbaProcedureParam] | None = None
    attributes: list[VbaSymbolAttribute] | None = None
    # Finer declaration kind for constants and enums: "constant" | "enum" | "enumMember".
    symbol_kind: str | None = None


@dataclass(frozen=True, slots=True)
class ImplicitMember:
    """A member a module has that its own text never declares: a UserForm's
    designer-declared control, with the type a member lookup resolves it against
    ("MSForms.ListBox"), and what the designer knows of its contents where the
    native reader got it (XLIDE issue #315). Upstream's FormControlInfo; absent
    facts are unknown."""

    name: str
    type: str
    # A MultiPage's page names, in page order.
    pages: tuple[str, ...] | None = None
    # A ListBox or ComboBox with no RowSource: its list starts empty.
    list_starts_empty: bool | None = None
    # The event-source class for a control when it differs from `type`.
    event_class: str | None = None


@dataclass(slots=True)
class VbaProjectClassMembers:
    """Public member surface for an object type, standard module, or user Type."""

    name: str
    # "class" | "document" | "userform" | "userType" | "standardModule" | "enum"
    kind: str
    module_name: str
    members: list[VbaProjectClassMember] = field(default_factory=list)
    # Interfaces named by module-level Implements statements.
    implements: list[str] | None = None
    # True when the member list is complete enough to prove absence.
    exhaustive: bool | None = None
    # Whether the module has a default instance (`Attribute VB_PredeclaredId =
    # True`). Documents and forms always do; for a class, None means the header
    # was not seen, which is unknown rather than no.
    predeclared_id: bool | None = None
    # The host class the module's designer makes it: an Access form's
    # `Access.Form`. None for a UserForm, which is always an MSForms.UserForm.
    designer_class: str | None = None
    # Which host object a document module is, where the host said: a renamed
    # ThisWorkbook is still a `workbook`. None for every other kind, and where only
    # the code name can tell. An EventHandlerDocumentType value.
    document_type: str | None = None
    # The names of the module's Private members, which `members` leaves out.
    # No reference through an object reaches one, `Me.` included: that is
    # "Method or data member not found" wherever the rest of the surface
    # cannot prove absence (XLIDE issue #219).
    private_members: list[str] | None = None


@dataclass(slots=True)
class ModuleSymbols:
    """The symbol view of a single module."""

    module_name: str
    module_kind: ModuleSymbolKind
    # The module itself as a top-level symbol (with all members as children).
    root: VbaSymbol
    # Flat list of every symbol in the module, including nested ones.
    all: list[VbaSymbol]
    # The type a DefType line gives names declared with no type, by their
    # lowercased first letter (XLIDE issue #285). None with no DefType line.
    def_types: Mapping[str, str] | None = None
    # With a DefType line and no Option Explicit: the names each procedure
    # assigns without declaring them, by the procedure's start offset. Each is
    # a local the DefType types (XLIDE issue #285).
    implicit_locals: Mapping[int, frozenset[str]] | None = None


def procedure_kind_keyword(kind: VbaSymbolKind) -> str:
    return "Function" if kind is VbaSymbolKind.FUNCTION else "Sub"


def _quote_vba_string(value: str) -> str:
    return '"' + value.replace('"', '""') + '"'


def format_procedure_param_label(param: VbaProcedureParam, include_passing: bool = False) -> str:
    label = param.name
    if param.is_array:
        label += "()"
    if param.type_:
        label += f" As {param.type_}"
    if param.default_raw:
        label += f" = {param.default_raw}"
    if param.param_array:
        label = f"ParamArray {label}"
    if include_passing and not param.param_array:
        if param.by_val:
            label = f"ByVal {label}"
        elif param.by_ref:
            label = f"ByRef {label}"
    return f"[{label}]" if param.optional else label


def procedure_signature_label(procedure: VbaProcedureSignature) -> str:
    params = ", ".join(
        format_procedure_param_label(p, include_passing=bool(procedure.external))
        for p in procedure.params
    )
    returns = (
        f" As {procedure.return_type}"
        if (procedure.kind is VbaSymbolKind.FUNCTION and procedure.return_type)
        else ""
    )
    return f"{procedure.name}({params}){returns}"


def procedure_declaration_signature(procedure: VbaProcedureSignature) -> str:
    if procedure.external:
        keyword = procedure_kind_keyword(procedure.kind)
        ptr_safe = "PtrSafe " if procedure.ptr_safe else ""
        lib = f" Lib {_quote_vba_string(procedure.lib_name)}" if procedure.lib_name else ""
        alias = f" Alias {_quote_vba_string(procedure.alias_name)}" if procedure.alias_name else ""
        external_target = f"{lib}{alias} " if (lib or alias) else ""
        params = ", ".join(
            format_procedure_param_label(p, include_passing=True) for p in procedure.params
        )
        returns = (
            f" As {procedure.return_type}"
            if (procedure.kind is VbaSymbolKind.FUNCTION and procedure.return_type)
            else ""
        )
        return f"Declare {ptr_safe}{keyword} {procedure.name}{external_target}({params}){returns}"
    return f"{procedure_kind_keyword(procedure.kind)} {procedure_signature_label(procedure)}"


def is_access_designer_class(designer_class: str | None) -> bool:
    """Whether a designer's class is an Access form's or report's. Its module is
    a form module as a UserForm's is, but its base is the Access library's
    class, with Access events, and its member list comes from the design's
    TypeInfo stream: the sections, the controls, and on a bound design the
    fields of its record source."""
    lower = designer_class.lower() if designer_class else None
    return lower in ("access.form", "access.report")


# Upstream renamed isDataBoundDesignerClass to isAccessDesignerClass; the old
# name stays until every caller has moved to the new one.
is_data_bound_designer_class = is_access_designer_class


def qualified_procedure_key(module_name: str, name: str) -> str:
    """Lowercased key used for module-qualified procedure lookups."""
    return f"{module_name.lower()}.{name.lower()}"


def is_bare_callable_kind(kind: VbaSymbolKind) -> bool:
    """True for bare callables: Sub, Function, and external Declare statements."""
    return kind is VbaSymbolKind.SUB or kind is VbaSymbolKind.FUNCTION or kind is VbaSymbolKind.DECLARE


def procedure_params_from_symbol(
    symbol: VbaSymbol, include_passing: bool = False
) -> list[VbaProcedureParam]:
    """Converts a symbol's parameter children into the shared callable param model."""
    out: list[VbaProcedureParam] = []
    for child in symbol.children or []:
        if child.kind is not VbaSymbolKind.PARAMETER:
            continue
        param = VbaProcedureParam(
            name=child.name,
            type_=child.as_type,
            optional=child.optional or False,
            param_array=child.param_array or False,
            is_array=child.is_array or False,
        )
        if child.default_raw is not None:
            param.default_raw = child.default_raw
        if include_passing:
            if child.by_val:
                param.by_val = True
            elif child.by_ref:
                param.by_ref = True
        out.append(param)
    return out


def _callable_kind_for_symbol(symbol: VbaSymbol) -> VbaSymbolKind:
    if symbol.kind is VbaSymbolKind.DECLARE:
        return VbaSymbolKind.FUNCTION if symbol.declare_kind == "Function" else VbaSymbolKind.SUB
    return symbol.kind  # already SUB or FUNCTION


_DEF_TYPE_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*\Z")


def def_type_for(def_types: Mapping[str, str] | None, name: str) -> str | None:
    """The type a module's DefType lines give a name declared with no type, by its
    first character: `DefInt A-Z` then `Dim i` is an Integer (XLIDE issue #285). A
    Variant is no type to report on, so it gives None, as no DefType does."""
    type_ = (
        def_types.get(name[0].lower())
        if def_types is not None and _DEF_TYPE_NAME_RE.match(name) is not None
        else None
    )
    return None if type_ in ("Variant", "Decimal") else type_


def procedure_signature_with_def_types(
    signature: VbaProcedureSignature, def_types: Mapping[str, str] | None
) -> VbaProcedureSignature:
    """A procedure's signature with its untyped result and parameters typed by the
    DefType lines of the module that declares it, as VBA types them. A caller in
    another module sees those types, whatever its own DefType lines say (XLIDE
    issue #1411, measured in Excel, Word, PowerPoint and Access 16.0)."""
    if not def_types or signature.external:
        return signature
    return replace(
        signature,
        params=[
            param if param.type_ or param.param_array else replace(param, type_=def_type_for(def_types, param.name))
            for param in signature.params
        ],
        return_type=signature.return_type
        if signature.return_type is not None
        else (def_type_for(def_types, signature.name) if signature.kind is VbaSymbolKind.FUNCTION else None),
    )


def procedure_signature_from_symbol(symbol: VbaSymbol) -> VbaProcedureSignature | None:
    """Converts a Sub/Function/Declare symbol into the shared callable signature."""
    if not is_bare_callable_kind(symbol.kind):
        return None
    external = symbol.kind is VbaSymbolKind.DECLARE
    kind = _callable_kind_for_symbol(symbol)
    signature = VbaProcedureSignature(
        name=symbol.name,
        module_name=symbol.module_name,
        kind=kind,
        params=procedure_params_from_symbol(symbol, include_passing=True),
        return_type=symbol.as_type,
        visibility=symbol.visibility,
        external=external or None,
        ptr_safe=symbol.ptr_safe,
        lib_name=symbol.lib_name,
        alias_name=symbol.alias_name,
    )
    signature.signature = (
        procedure_declaration_signature(signature)
        if external
        else procedure_signature_label(signature)
    )
    return signature


def is_procedure_kind(kind: VbaSymbolKind) -> bool:
    """True for the five source procedure body symbol kinds."""
    return kind in (
        VbaSymbolKind.SUB,
        VbaSymbolKind.FUNCTION,
        VbaSymbolKind.PROPERTY_GET,
        VbaSymbolKind.PROPERTY_LET,
        VbaSymbolKind.PROPERTY_SET,
    )


# Re-exported convenience for callers iterating params.
__all__ = [
    "ModuleSymbolKind",
    "VbaSymbolKind",
    "SymbolVisibility",
    "VbaProjectTypeKind",
    "VbaSymbol",
    "VbaSymbolAttribute",
    "VbaProcedureParam",
    "VbaProcedureSignature",
    "VbaProjectTypeName",
    "VbaProjectClassMemberDefinition",
    "VbaProjectClassMember",
    "VbaProjectClassMembers",
    "ModuleSymbols",
    "procedure_kind_keyword",
    "format_procedure_param_label",
    "procedure_signature_label",
    "procedure_declaration_signature",
    "is_access_designer_class",
    "qualified_procedure_key",
    "is_bare_callable_kind",
    "procedure_params_from_symbol",
    "procedure_signature_from_symbol",
    "def_type_for",
    "procedure_signature_with_def_types",
    "is_procedure_kind",
]
