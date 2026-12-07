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


# e980c3eb: five findings agree with the VBE (findings1726.test.ts, its
# issue1726.json fixture). The mismatched-end-keyword cases belong to the
# editor's structural layer, which the port does not have, and the fixes are
# out of scope.

_HELPERS_1726 = (
    "Option Explicit\r\nPrivate Sub Helper(ByVal a As Long, ByVal b As Long)\r\nEnd Sub\r\n"
    "Private Function Twice(ByVal a As Long, Optional ByVal b As Long) As Long\r\nEnd Function\r\n"
    "Public Sub XlideOracleEntry()\r\n    Dim n As Long\r\n"
)


def _analyze_1726(source: str) -> list[Any]:
    options = AnalyzeModuleOptions(
        module_name="XlideOracleModule", module_kind=ModuleSymbolKind.STANDARD, known_identifiers=frozenset()
    )
    return analyze_module(source, options)


def _error_codes_1726(source: str) -> list[str]:
    return [d.code for d in _analyze_1726(source) if d.severity is DiagnosticSeverity.ERROR]


def _body_1726(*lines: str) -> str:
    return _HELPERS_1726 + "".join(f"{line}\r\n" for line in lines) + "End Sub\r\n"


_CASES_1726 = {
    "if_call_noparens": (["    If True Then Call Helper 1, 2"], "call-requires-parens"),
    "if_else_call_noparens": (["    If True Then n = 1 Else Call Helper 1, 2"], "call-requires-parens"),
    "if_call_noparens_then_else": (["    If True Then Call Helper 1, 2 Else n = 1"], "call-requires-parens"),
    "colon_call_noparens": (["    Call Helper 1, 2: n = 1"], "call-requires-parens"),
    "if_expr_noparens": (["    If True Then n = Twice 3"], "expression-call-requires-parens"),
    "if_else_expr_noparens": (["    If True Then n = 1 Else n = Twice 3"], "expression-call-requires-parens"),
    "if_expr_noparens_then_else": (["    If True Then n = Twice 3, 4 Else n = 1"], "expression-call-requires-parens"),
    "if_condition_noparens": (["    If Twice 3 > 2 Then", "    End If"], "expression-call-requires-parens"),
    "if_condition_noparens_one_line": (["    If Twice 3 > 2 Then n = 1"], "expression-call-requires-parens"),
    "elseif_condition_noparens": (
        ["    If n = 1 Then", "    ElseIf Twice 3 > 2 Then", "    End If"],
        "expression-call-requires-parens",
    ),
    "do_while_condition_noparens": (["    Do While Twice 3 > 2", "    Loop"], "expression-call-requires-parens"),
    "do_until_condition_noparens": (["    Do Until Twice 3 > 2", "    Loop"], "expression-call-requires-parens"),
    "loop_while_condition_noparens": (["    Do", "    Loop While Twice 3 > 2"], "expression-call-requires-parens"),
    "loop_until_condition_noparens": (["    Do", "    Loop Until Twice 3 > 2"], "expression-call-requires-parens"),
    "while_condition_noparens": (["    While Twice 3 > 2", "    Wend"], "expression-call-requires-parens"),
    "if_beep_parens": (["    If True Then Beep()"], "call-statement-forbids-parens"),
    "if_else_beep_parens": (["    If True Then n = 1 Else Beep()"], "call-statement-forbids-parens"),
    "if_doevents_parens": (["    If True Then DoEvents()"], "call-statement-forbids-parens"),
    "if_condition_parens_ok": (["    If Twice(3) > 2 Then", "    End If"], ""),
    "if_call_parens_ok": (["    If True Then Call Helper(1, 2)"], ""),
    "if_beep_ok": (["    If True Then Beep"], ""),
    "if_function_then_operator_ok": (["    If Twice(1) - 1 > 0 And Not Twice(2) = 3 Then n = 1"], ""),
}


@pytest.mark.parametrize("case_id", list(_CASES_1726))
@pytest.mark.parametrize("eol", ["\r\n", "\n"])
def test_finding_agrees_with_the_vbe(case_id: str, eol: str) -> None:
    lines, code = _CASES_1726[case_id]
    source = _body_1726(*lines).replace("\r\n", eol)
    found = _analyze_1726(source)
    errors = [d for d in found if d.severity is DiagnosticSeverity.ERROR]
    assert bool(errors) == bool(code)
    if code:
        assert any(d.code == code for d in errors)


def test_call_that_needs_parentheses_is_that_rule_alone() -> None:
    # argument-count used to stand in for it inside a one-line If, and to say
    # "Argument not optional" beside it on a line of its own.
    for case_id in ["if_call_noparens", "if_else_call_noparens", "colon_call_noparens"]:
        assert _error_codes_1726(_body_1726(*_CASES_1726[case_id][0])) == ["call-requires-parens"], case_id
    for case_id in ["if_expr_noparens", "if_else_expr_noparens", "if_condition_noparens", "while_condition_noparens"]:
        assert _error_codes_1726(_body_1726(*_CASES_1726[case_id][0])) == ["expression-call-requires-parens"], case_id


def test_name_declared_in_both_arms_and_never_used_is_unused() -> None:
    both_arms = (
        "Option Explicit\r\nPublic Sub XlideOracleEntry()\r\n#If VBA7 Then\r\n    Dim spare As LongPtr\r\n"
        "#Else\r\n    Dim spare As Long\r\n#End If\r\nEnd Sub\r\n"
    )
    codes = [d.code for d in _analyze_1726(both_arms)]
    assert "unused-variable" in codes
    assert "variable-never-read" not in codes
    # Assigned in the arm that compiles, it is still never read.
    assigned = "\n".join(
        ["Option Explicit", "Public Sub Main()", "#If VBA7 Then", "    Dim spare As LongPtr", "#Else",
         "    Dim spare As Long", "#End If", "    spare = 1", "End Sub", ""]
    )
    assert "variable-never-read" in [d.code for d in _analyze_1726(assigned)]
    # The same at module level.
    module_level = "\n".join(
        ["Option Explicit", "#If VBA7 Then", "Private spare As LongPtr", "#Else", "Private spare As Long", "#End If", ""]
    )
    codes = [d.code for d in _analyze_1726(module_level)]
    assert "unused-variable" in codes
    assert "variable-never-read" not in codes


def test_block_header_inside_inactive_if_arm_is_left_alone() -> None:
    source = "\n".join(
        ["Option Explicit", "Private Function Twice(ByVal a As Long) As Long", "End Function", "Public Sub Main()",
         "#If Mac Then", "    If Twice 3 > 2 Then", "    End If", "#End If", "End Sub", ""]
    )
    assert _error_codes_1726(source) == []


# tooFewArguments.test.ts: a Call with its arguments outside parentheses in a
# one-line If's branch is call-requires-parens, as on a line of its own.


@pytest.mark.parametrize("line", ['If v Then Call MsgBox "hello"', 'If v Then v = 1 Else Call MsgBox "hello"'])
def test_branch_call_outside_parentheses_is_call_requires_parens(line: str) -> None:
    source = f"Option Explicit\nPublic Sub Main()\n    Dim v As Variant\n    {line}\nEnd Sub\n"
    found = analyze_module(source, AnalyzeModuleOptions(module_name="M", module_kind=ModuleSymbolKind.STANDARD))
    assert [d.code for d in found if d.code == "argument-count"] == []
    assert [d.code for d in found if d.severity is DiagnosticSeverity.ERROR] == ["call-requires-parens"]
