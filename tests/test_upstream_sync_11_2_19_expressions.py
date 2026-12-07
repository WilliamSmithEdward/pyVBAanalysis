"""Expression and declaration shapes from the XLIDE 11.2.19 sync.

Each section names the upstream commit it ports; the cases are upstream's own
tests for that commit.
"""

from __future__ import annotations

import re
from typing import Any

import pytest

from pyvbaanalysis import analyze_module, analyze_project
from pyvbaanalysis.diagnostics import AnalyzeModuleOptions
from pyvbaanalysis.diagnostics.model import DiagnosticSeverity
from pyvbaanalysis.symbols import ModuleInput, ModuleSymbolKind

# 33ef5883 and 01cadce5: a name after a type where a type is named
# (memberAfterClassName1720.test.ts).

_WIDGET = "Option Explicit\r\nPublic Function Count() As Long\r\nEnd Function\r\n"
_HOSTS = {"excel": "Excel", "word": "Word", "powerpoint": "PowerPoint", "access": "Access"}
_HOST_ENUM = {
    "excel": "XlDirection.xlUp",
    "word": "WdColor.wdColorRed",
    "powerpoint": "PpSlideLayout.ppLayoutBlank",
    "access": "AcFormView.acNormal",
}
_DEFAULT_REFERENCES = {
    "excel": ["VBA", "Excel", "stdole", "Office"],
    "word": ["VBA", "Word", "stdole", "Office"],
    "powerpoint": ["VBA", "PowerPoint", "stdole", "Office"],
    "access": ["VBA", "Access", "stdole", "DAO"],
}
_PROJECT_NAME = "VBAProject"
_KINDS = {
    "class": ModuleSymbolKind.CLASS,
    "userform": ModuleSymbolKind.USERFORM,
    "document": ModuleSymbolKind.DOCUMENT,
}


def _errors(
    line: str,
    host: str = "excel",
    references: list[str] | None = None,
    prelude: tuple[str, ...] = (),
    modules: tuple[tuple[str, str], ...] = (),
) -> list[str]:
    """The compile errors reported for one line of a procedure, as `code: compile error`."""
    source = "\r\n".join(["Option Explicit", *prelude, "Public Sub Probe()", f"    {line}", "End Sub", ""])
    inputs = [
        ModuleInput("Widget", ModuleSymbolKind.CLASS, _WIDGET),
        *(ModuleInput(name, _KINDS[kind], "Option Explicit\r\n") for name, kind in modules),
        ModuleInput("M", ModuleSymbolKind.STANDARD, source),
    ]
    extra: dict[str, Any] = {"referenced_libraries": references, "project_name": _PROJECT_NAME} if references else {}
    found = analyze_project(inputs, only=["M"], host=host, **extra)["M"]
    out = []
    for d in found:
        if d.severity is not DiagnosticSeverity.ERROR:
            continue
        match = re.search(r"This is a VBE compile error: ([^.]+)\.", d.message)
        out.append(f"{d.code}: {match.group(1) if match else d.message}")
    return out


_MISMATCH = ["invalid-as-type-name: Type mismatch"]
_UNDEFINED_TYPE = ["invalid-as-type-name: User-defined type not defined"]
_AUTOMATION = ["invalid-as-type-name: Automation type not supported in Visual Basic"]
_MISSING_LIBRARY = ["missing-library-reference: User-defined type not defined"]


def _both(line: str, host: str, expected: list[str], **sent: Any) -> None:
    assert _errors(line, host, _DEFAULT_REFERENCES[host], **sent) == expected, f"{line} (references known)"
    assert _errors(line, host, **sent) == expected, f"{line} (references unknown)"


_MISMATCH_LINES = [
    "Debug.Print New Collection.Count",
    "Dim n As Long: n = New Collection.Count",
    "Debug.Print New VBA.Collection.Count",
    "Dim c As New Collection.Count",
    "Dim c As Collection.Count",
    "Debug.Print New {host}.Application.Name",
    "With New Collection.Count: End With",
    "Dim o As Object: Set o = New Collection.Item",
    "Debug.Print New Collection.Nope",
    "Debug.Print New ErrObject.Number",
    "Dim e As ErrObject.Number",
    "Dim a As Application.Name",
    "Dim k As VbMsgBoxResult.vbYes",
    "Dim k As {enum}",
]


@pytest.mark.parametrize("host", list(_HOSTS))
@pytest.mark.parametrize("line", _MISMATCH_LINES)
def test_member_after_library_type_is_type_mismatch(host: str, line: str) -> None:
    _both(line.format(host=_HOSTS[host], enum=_HOST_ENUM[host]), host, _MISMATCH)


@pytest.mark.parametrize("host", list(_HOSTS))
def test_member_after_referenced_library_class_is_type_mismatch(host: str) -> None:
    for line in ["Dim p As StdPicture.Handle", "Debug.Print New StdFont.Name", "Debug.Print New stdole.StdFont.Name"]:
        assert _errors(line, host, _DEFAULT_REFERENCES[host]) == _MISMATCH, line
    references = [*_DEFAULT_REFERENCES[host], "Scripting"]
    assert _errors("Debug.Print New Dictionary.Count", host, references) == _MISMATCH
    assert _errors("Debug.Print New Scripting.Dictionary.Count", host, references) == _MISMATCH


@pytest.mark.parametrize("host", list(_HOSTS))
def test_member_after_vba_module_is_automation_type(host: str) -> None:
    _both("Dim s As Strings.Left", host, _AUTOMATION)


_FORM = (("UserForm1", "userform"),)
_PROJECT_TYPE_CASES: list[tuple[str, dict[str, Any]]] = [
    ("Debug.Print New Widget.Count", {}),
    ("Dim w As Widget.Count", {}),
    ("Dim k As Colour.Red", {"prelude": ("Public Enum Colour", "    Red = 1", "End Enum")}),
    ("Dim k As Shade.Dark", {"prelude": ("Private Enum Shade", "    Dark = 1", "End Enum")}),
    ("Dim t As Point2.X", {"prelude": ("Public Type Point2", "    X As Long", "End Type")}),
    ("Dim f As UserForm1.Caption", {"modules": _FORM}),
    ("Debug.Print New UserForm1.Caption", {"modules": _FORM}),
]


@pytest.mark.parametrize("host", list(_HOSTS))
@pytest.mark.parametrize(("line", "sent"), _PROJECT_TYPE_CASES)
def test_member_after_project_type_is_undefined_type(host: str, line: str, sent: dict[str, Any]) -> None:
    _both(line, host, _UNDEFINED_TYPE, **sent)


@pytest.mark.parametrize("host", list(_HOSTS))
def test_member_after_class_behind_project_name(host: str) -> None:
    refs = _DEFAULT_REFERENCES[host]
    assert _errors(f"Debug.Print New {_PROJECT_NAME}.Widget.Count", host, refs) == _UNDEFINED_TYPE
    assert _errors(f"Dim w As {_PROJECT_NAME}.Widget.Count", host, refs) == _UNDEFINED_TYPE
    assert _errors(f"Dim w As {_PROJECT_NAME}.Widget", host, refs) == []


@pytest.mark.parametrize("host", list(_HOSTS))
def test_type_alone_and_qualified_type_are_left_alone(host: str) -> None:
    for line in [
        "Debug.Print New Collection",
        "Dim c As New Collection",
        "Dim c As Collection",
        "Dim c As New VBA.Collection",
        f"Dim a As {_HOSTS[host]}.Application",
        "Dim w As New Widget",
        "Dim w As Widget",
        "Dim k As VbMsgBoxResult",
        "Dim e As ErrObject",
        "Dim p As StdPicture",
        "Dim p As stdole.StdPicture",
        "With New Collection\r\n        .Add 1\r\n        Debug.Print .Count\r\n    End With",
    ]:
        _both(line, host, [])


@pytest.mark.parametrize("host", list(_HOSTS))
def test_name_that_is_no_type_is_still_missing_library(host: str) -> None:
    assert _errors("Debug.Print New Nope.Thing", host, _DEFAULT_REFERENCES[host]) == _MISSING_LIBRARY


@pytest.mark.parametrize(("host", "name"), [("excel", "ThisWorkbook"), ("excel", "Sheet1"), ("word", "ThisDocument")])
def test_member_after_document_module_is_undefined_type(host: str, name: str) -> None:
    modules = ((name, "document"),)
    _both(f"Dim d As {name}.Name", host, _UNDEFINED_TYPE, modules=modules)
    _both(f"Debug.Print New {name}.Name", host, _UNDEFINED_TYPE, modules=modules)


def test_class_of_library_the_project_may_not_have_follows_references() -> None:
    for host in ("excel", "word", "powerpoint"):
        assert _errors("Dim b As CommandBar.Name", host, _DEFAULT_REFERENCES[host]) == _MISMATCH, host
        assert _errors("Dim b As Office.CommandBar.Name", host, _DEFAULT_REFERENCES[host]) == _MISMATCH, host
    access = _DEFAULT_REFERENCES["access"]
    assert _errors("Dim b As CommandBar.Name", "access", access) == _MISSING_LIBRARY
    assert _errors("Dim b As Office.CommandBar.Name", "access", access) == _MISSING_LIBRARY
    assert _errors("Dim b As CommandBar.Name", "access", [*access, "Office"]) == _MISMATCH


def test_dictionary_where_no_library_has_one() -> None:
    for host in ("excel", "powerpoint", "access"):
        assert _errors("Debug.Print New Dictionary.Count", host, _DEFAULT_REFERENCES[host]) == _MISSING_LIBRARY, host
    assert _errors("Debug.Print New Dictionary.Count", "word", _DEFAULT_REFERENCES["word"]) == _MISMATCH


def test_member_after_type_message_and_span() -> None:
    source = "Option Explicit\r\nPublic Sub Probe()\r\n    Debug.Print New Collection.Count\r\nEnd Sub\r\n"
    found = analyze_project([ModuleInput("M", ModuleSymbolKind.STANDARD, source)], host="excel")["M"]
    [hit] = [d for d in found if d.code == "invalid-as-type-name"]
    assert source[hit.span.start : hit.span.end] == "Collection.Count"
    assert "'Collection' is a class or Enum of a library" in hit.message
    assert "'Collection.Count' is no type" in hit.message
    assert not re.search(r"reference|CreateObject", hit.message, re.IGNORECASE)


# dd50d934: the malformedLines hunk only; the quick fixes are out of scope
# (quickFixAudit187.test.ts).


def _procedure(*body: str) -> str:
    lines = ["Option Explicit", "Public Sub Main()", "    Dim c As Collection", "    Dim n As Long"]
    return "\n".join([*lines, *(f"    {line}" for line in body), "End Sub", ""])


def _module_errors(source: str) -> list[str]:
    found = analyze_module(source, AnalyzeModuleOptions(module_name="M", module_kind=ModuleSymbolKind.STANDARD))
    return [d.code for d in found if d.severity is DiagnosticSeverity.ERROR]


@pytest.mark.parametrize(
    "line",
    [
        "If False Then Debug.Print 1 Else Set c = New Collection",
        "If False Then Debug.Print 1 Else Let n = 2",
        "If False Then Debug.Print 1 Else Call Beep",
        "If False Then Debug.Print Else Set c = Nothing",
        "If False Then Debug.Print 1; 2 Else Set c = Nothing",
    ],
)
def test_statement_after_one_line_if_else_is_no_print_list(line: str) -> None:
    assert _module_errors(_procedure(line)) == []


def test_statement_keyword_inside_print_list_is_still_refused() -> None:
    found = analyze_module(_procedure("If False Then Debug.Print Set Else n = 2"), AnalyzeModuleOptions(module_name="M"))
    assert "reserved-keyword-in-expression" in [d.code for d in found]
