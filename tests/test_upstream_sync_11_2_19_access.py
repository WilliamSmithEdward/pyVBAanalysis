"""Host, Access and project-option contracts from the XLIDE 11.2.19 sync.

Each section names the upstream commit it ports; the cases are upstream's own
tests for that commit.
"""

from __future__ import annotations

import re
from typing import Any

import pytest
from oracle_support import _DEFAULT_DOCUMENT_MODULES, _RAW_CASES, oracle_module_input, oracle_project_references

from pyvbaanalysis import analyze_module, analyze_module_options_for
from pyvbaanalysis.conditional import ConditionalCompilationEnvironment
from pyvbaanalysis.diagnostics.model import DiagnosticEvidenceKind, DiagnosticSeverity
from pyvbaanalysis.diagnostics.rule_metadata import diagnostic_metadata_for_code
from pyvbaanalysis.host.host_model import get_host_global_members, resolve_host_constant
from pyvbaanalysis.host.host_registry import host_object_model_for_tokens
from pyvbaanalysis.symbols import ProjectIndex


def _diagnostics(modules: list[dict[str, Any]], host: str, case_id: str | None = None) -> list[Any]:
    """Every module's findings, each analyzed with the project the oracle compiled."""
    index = ProjectIndex()
    inputs = [oracle_module_input(module) for module in modules]
    named = {one.module_name.lower() for one in inputs}
    for module_input in [
        *inputs,
        *(
            oracle_module_input({"name": name, "type": "document", "source": ""})
            for name in _DEFAULT_DOCUMENT_MODULES[host]
            if name.lower() not in named
        ),
    ]:
        index.set_module(module_input)
    references = oracle_project_references(case_id) if case_id is not None else {}
    out: list[Any] = []
    for module_input in inputs:
        opts = analyze_module_options_for(
            index,
            module_input.module_name,
            module_input.module_kind,
            host=host,
            conditional_compilation=ConditionalCompilationEnvironment(project_constants={}),
            **references,
        )
        out.extend(analyze_module(module_input.source, opts))
    return out


def _error_codes(modules: list[dict[str, Any]], host: str, case_id: str | None = None) -> list[str]:
    return [d.code for d in _diagnostics(modules, host, case_id) if d.severity is DiagnosticSeverity.ERROR]


def _standard(*lines: str) -> list[dict[str, Any]]:
    return [{"name": "XlideOracleModule", "type": "standard", "source": "\r\n".join(["Option Explicit", *lines, ""])}]


# 340ffcad: an Access module binds every Application member bare
# (hostGlobalNames1735.test.ts, stdoleNames.test.ts).

# How many names each library's app object carries, hidden ones included.
_MEASURED_COUNT = {"excel": 47, "word": 76, "powerpoint": 15, "access": 156}


@pytest.mark.parametrize("host", sorted(_MEASURED_COUNT))
def test_app_object_names_match_each_library(host: str) -> None:
    model = host_object_model_for_tokens([host])
    assert len(get_host_global_members(model)) == _MEASURED_COUNT[host]


_CALL_CASES = [raw for raw in _RAW_CASES.values() if re.match(r"^issue1735_[a-z]+_call_", raw["id"])]

# Refused by the VBE and not reported: a property's index, a Sub read as a value,
# a method's result discarded, and Print's list, none of which the argument count
# reaches.
_CALL_KNOWN_QUIET = frozenset(
    {
        "Debug.Print Nz",
        'Debug.Print DLookup("a", "b"); Nz',
        "v = Range",
        "Range",
        'Range "A1"',
        'Range "A1", "B1", "C1"',
        "Cells 1, 2, 3",
    }
)


def test_bare_call_fixtures_cover_excel_word_and_access() -> None:
    assert {raw.get("host") or "excel" for raw in _CALL_CASES} == {"excel", "word", "access"}


@pytest.mark.parametrize("raw", _CALL_CASES, ids=[raw["id"] for raw in _CALL_CASES])
def test_bare_app_object_method_without_parentheses(raw: dict[str, Any]) -> None:
    line = raw["modules"][0]["source"].split("\r\n")[3].strip()
    got = _error_codes(raw["modules"], raw.get("host") or "excel", raw["id"])
    if raw["expected"] == "accepted" or line in _CALL_KNOWN_QUIET:
        assert got == [], line
    else:
        assert got == ["argument-count"], line


def test_a_declared_name_keeps_its_declaration() -> None:
    assert _error_codes(_standard("Private Sub Echo()", "End Sub", "Sub Main()", "    Echo", "End Sub"), "access") == []
    assert (
        _error_codes(
            _standard("Sub Main()", "    Dim Nz As Long", "    Nz = 1", "    Debug.Print Nz + 1", "End Sub"), "access"
        )
        == []
    )
    assert (
        _error_codes(
            _standard(
                "Sub Main()",
                "    Dim v As Variant",
                "    v = Application.Nz(1)",
                "Echo:",
                "    Application.Echo True",
                "End Sub",
            ),
            "access",
        )
        == []
    )


def test_access_load_picture_takes_one_argument() -> None:
    def procedure(line: str) -> list[dict[str, Any]]:
        return _standard("Sub Main()", "    Dim p As Object", f"    {line}", "End Sub")

    assert _error_codes(procedure('Set p = LoadPicture("")'), "access") == []
    assert _error_codes(procedure('Set p = LoadPicture("", 1, 1, 0)'), "access") == ["argument-count"]


@pytest.mark.parametrize("name", ["DLookup", "DCount", "Nz", "CurrentDb", "SysCmd", "TempVars", "CurrentUser"])
def test_access_names_its_application_members_bare(name: str) -> None:
    lines = ("Sub Main()", "    Dim v As Variant", f"    v = {name}", "End Sub")
    found = [d.code for d in _diagnostics(_standard(*lines), "access") if d.code == "undeclared-variable"]
    assert found == []


# 3de8cb45: every constant a host's type library declares is a name
# (accessModuleConstants1736.test.ts).


def test_access_module_constant_in_the_reported_handler() -> None:
    source = "\r\n".join(
        [
            "Option Explicit",
            "Private Sub Email_NotInList(NewData As String, Response As Integer)",
            "    Response = acDataErrContinue",
            "End Sub",
            "",
        ]
    )
    assert _error_codes([{"name": "XlideOracleModule", "type": "standard", "source": source}], "access") == []


@pytest.mark.parametrize(
    "name, value",
    [
        ("acDataErrContinue", 0), ("acDataErrDisplay", 1), ("acDataErrAdded", 2), ("acDeleteOK", 0),
        ("acDeleteCancel", 1), ("acLBInitialize", 0), ("acObjStateOpen", 1), ("acOLEVerbOpen", -2),
        ("acFormatRTF", "Rich Text Format (*.rtf)"), ("A_FORM", 2), ("DATA_ERRCONTINUE", 0),
        ("SYSCMD_ACCESSVER", 7), ("V_STRING", 8),
    ],
)  # fmt: skip
def test_access_module_constant_values(name: str, value: object) -> None:
    model = host_object_model_for_tokens(["access"])
    found = resolve_host_constant(name, model)
    assert found is not None and found.get("value") == value
    lowered = resolve_host_constant(name.lower(), model)
    assert lowered is not None and lowered["name"] == name


def test_hidden_and_newer_constants_are_known() -> None:
    access = host_object_model_for_tokens(["access"])
    hidden = resolve_host_constant("acDataAccessPage", access)
    assert hidden is not None and (hidden.get("type"), hidden.get("value"), hidden.get("hidden")) == (
        "AcObjectType",
        6,
        True,
    )
    pp = resolve_host_constant("ppSaveAsHTML", host_object_model_for_tokens(["powerpoint"]))
    assert pp is not None and (pp.get("value"), pp.get("hidden")) == (12, True)
    excel = host_object_model_for_tokens(["excel"])
    v16 = resolve_host_constant("xlPivotTableVersion16", excel)
    assert v16 is not None and (v16.get("type"), v16.get("value")) == ("XlPivotTableVersionList", 6)
    latest = resolve_host_constant("xlLatest", excel)
    assert latest is not None and (latest.get("type"), latest.get("value")) == ("XlPythonRuntime", 1)
    layout = resolve_host_constant("xlDialogPivotDefaultLayout", excel)
    assert layout is not None and layout.get("value") == 1361
    # AcCloseSave owns acSavePrompt; the modules' acPrompt is another name.
    owned = resolve_host_constant("acSavePrompt", access)
    assert owned is not None and owned.get("type") == "AcCloseSave"
    module_constant = resolve_host_constant("acPrompt", access)
    assert module_constant is not None and module_constant.get("type") is None


_CONSTANT_CASES = [raw for raw in _RAW_CASES.values() if raw["id"].startswith("issue1736_")]


def test_constant_fixtures_cover_every_host() -> None:
    assert {raw.get("host") or "excel" for raw in _CONSTANT_CASES} == {"excel", "word", "powerpoint", "access"}
    assert len([raw for raw in _CONSTANT_CASES if raw.get("host") == "access"]) > 450


@pytest.mark.parametrize("raw", _CONSTANT_CASES, ids=[raw["id"] for raw in _CONSTANT_CASES])
def test_measured_constant_fixture(raw: dict[str, Any]) -> None:
    # The refused ones are not reported: ProcKind's Let, Set and Get are keywords,
    # and Word declares emptyenum in two hidden enumerations.
    if raw["expected"] == "accepted":
        assert _error_codes(raw["modules"], raw.get("host") or "excel", raw["id"]) == []


# e0f9a2c0: an Access control goes into a Control (accessControlAsControl1750.test.ts).


def _control_errors(body: list[str], declarations: tuple[str, ...] = ()) -> list[str]:
    source = "\r\n".join(
        [
            "Option Explicit",
            "",
            "Private Sub Take(ByVal c As Control)",
            "End Sub",
            "",
            *declarations,
            "Public Sub Main()",
            *(f"    {line}" for line in body),
            "End Sub",
            "",
        ]
    )
    return [
        f"{d.code}: {d.message}"
        for d in _diagnostics([{"name": "Module1", "type": "standard", "source": source}], "access")
        if d.severity is DiagnosticSeverity.ERROR
    ]


# Every control class Access created and measured, as its library spells it.
_CONTROL_CLASSES = [
    "Label", "Rectangle", "Line", "Image", "CommandButton", "OptionButton", "CheckBox",
    "OptionGroup", "BoundObjectFrame", "TextBox", "ListBox", "ComboBox", "SubForm",
    "SubReport", "ObjectFrame", "PageBreak", "CustomControl", "ToggleButton", "TabControl", "Attachment",
    "WebBrowserControl", "NavigationControl", "NavigationButton", "Chart", "Edge", "Page",
]  # fmt: skip


@pytest.mark.parametrize("cls", _CONTROL_CLASSES)
def test_access_control_passes_to_a_control_parameter(cls: str) -> None:
    declarations = (f"Private Function Make{cls}() As {cls}", "End Function", "")
    assert _control_errors([f"Take Make{cls}"], declarations) == []


@pytest.mark.parametrize("cls", _CONTROL_CLASSES)
def test_access_control_sets_into_a_control_and_back(cls: str) -> None:
    assert _control_errors([f"Dim x As {cls}", "Dim c As Control", "Set c = x", "Set x = c"]) == []


def test_access_qualified_control_takes_a_control() -> None:
    assert _control_errors(["Dim t As TextBox", "Dim c As Access.Control", "Set c = t"]) == []


def test_access_control_class_still_refuses_another() -> None:
    found = _control_errors(["Dim t As TextBox", "Dim l As ListBox", "Set l = t"])
    assert len(found) == 1
    assert re.match(r"^assignment-object-type-mismatch: .*Run-time error '13'", found[0])


@pytest.mark.parametrize("cls", ["Form", "Report", "Section"])
def test_access_non_control_still_refused_as_control(cls: str) -> None:
    declarations = (f"Private Function Make{cls}() As {cls}", "End Function", "")
    found = _control_errors([f"Take Make{cls}"], declarations)
    assert len(found) == 1
    assert found[0].startswith("argument-type-mismatch: ")


# 8b5cc376: an index into an Item typed As Object is late bound
# (childrenDefaultMember1755.test.ts).


def _children_errors(parameter: str, line: str) -> list[str]:
    source = "\r\n".join(["Option Explicit", f"Public Sub Main({parameter})", f"    {line}", "End Sub", ""])
    return [
        f"{d.code}: {d.message}"
        for d in _diagnostics([{"name": "Module1", "type": "standard", "source": source}], "access")
        if d.severity is DiagnosticSeverity.ERROR
    ]


@pytest.mark.parametrize(
    "declaration, line",
    [
        ("c As Control", "Debug.Print c.Controls(0).Caption"),
        ("c As Control", "Debug.Print c.Controls.Item(0).Caption"),
        ("c As Control", 'MsgBox c.Controls(0).Caption & " cannot be empty!", vbOKOnly + vbExclamation'),
        ("t As TextBox", "Debug.Print t.Controls(0).Caption"),
        ("o As OptionGroup", "o.Controls(1).Enabled = False"),
        ("f As Form", "Debug.Print f.Controls(0).Caption"),
    ],
)
def test_indexed_children_item_is_late_bound(declaration: str, line: str) -> None:
    assert _children_errors(declaration, line) == []


def test_member_children_itself_lacks_still_reports() -> None:
    assert "Caption" in "\n".join(_children_errors("c As Control", "Debug.Print c.Controls.Caption"))


# b3d7e409: what a hunt over the Access surfaces turned up (accessSurfaceHunt.test.ts).

# 12535d65 widened the measured set with a second sweep: report events, a form's
# members, DoCmd, TempVars, DAO and Forms in a standard module, and the drawing
# forms through a late-bound Object in Excel, Word and PowerPoint.
_HUNT_RE = re.compile(
    r"^(access_report_drawing_|access_report_event_|access_form_|access_module_"
    r"|access_no_office_reference_|\w+_object_drawing_|\w+_property_arguments_)"
)
_HUNT_CASES = [raw for raw in _RAW_CASES.values() if _HUNT_RE.match(raw["id"])]


def _compile_errors(raw: dict[str, Any]) -> list[str]:
    """The compile errors the analyzer finds in the case's project, as the extension
    would."""
    return [
        f"{d.code}: {d.message}"
        for d in _diagnostics(raw["modules"], raw.get("host") or "excel", raw["id"])
        if (meta := diagnostic_metadata_for_code(d.code)) is not None
        and meta.diagnostic_kind is DiagnosticEvidenceKind.COMPILE_ERROR
    ]


def test_hunt_has_every_measured_case() -> None:
    assert len(_HUNT_CASES) == 159


@pytest.mark.parametrize("raw", _HUNT_CASES, ids=[raw["id"] for raw in _HUNT_CASES])
def test_hunt_error_exactly_where_the_host_refuses(raw: dict[str, Any]) -> None:
    found = _compile_errors(raw)
    assert (len(found) > 0) == (raw["expected"] == "rejected"), "\n".join(found)
