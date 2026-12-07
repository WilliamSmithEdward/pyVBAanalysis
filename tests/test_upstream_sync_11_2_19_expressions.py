"""Expression and declaration shapes from the XLIDE 11.2.19 sync.

Each section names the upstream commit it ports; the cases are upstream's own
tests for that commit.
"""

from __future__ import annotations

import json
import re
from typing import Any

import pytest
from oracle_support import CASES, oracle_false_positives, oracle_module_input

from pyvbaanalysis import analyze_module, analyze_project
from pyvbaanalysis.conditional import ConditionalCompilationEnvironment
from pyvbaanalysis.diagnostics import AnalyzeModuleOptions
from pyvbaanalysis.diagnostics.model import DiagnosticSeverity
from pyvbaanalysis.evidence import DATA_DIR
from pyvbaanalysis.symbols import BuildModuleSymbolsOptions, ModuleInput, ModuleSymbolKind, build_module_symbols

_ORACLE: list[dict[str, Any]] = json.loads((DATA_DIR / "vbe_oracle_cases.json").read_text(encoding="utf-8"))["cases"]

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


# e3f18388: an expression with a part missing (incompleteExpression1732.test.ts,
# the issue1732_* oracle cases).

_MEASURED_1732 = [case for case in _ORACLE if case["id"].startswith("issue1732_")]


def _errors_1732(source: str, host: str = "excel") -> list[Any]:
    options = AnalyzeModuleOptions(
        module_name="XlideOracleModule", module_kind=ModuleSymbolKind.STANDARD, host=host, known_identifiers=frozenset()
    )
    return [d for d in analyze_module(source, options) if d.severity is DiagnosticSeverity.ERROR]


def _by_name_1732(name: str) -> str:
    return str(next(case for case in _MEASURED_1732 if case["id"] == f"issue1732_excel_{name}")["modules"][0]["source"])


def _body_1732(*lines: str) -> str:
    return "\n".join(["Option Explicit", "Public Sub Main()", "    Dim n As Long", *(f"    {line}" for line in lines), "End Sub", ""])


def test_1732_has_every_measured_shape_in_four_hosts() -> None:
    assert len(_MEASURED_1732) == 864


@pytest.mark.parametrize("case", _MEASURED_1732, ids=[case["id"] for case in _MEASURED_1732])
def test_1732_error_exactly_where_the_vbe_refuses(case: dict[str, Any]) -> None:
    source = case["modules"][0]["source"]
    host = case.get("host", "excel")
    rejected = case["expected"] == "rejected"
    assert bool(_errors_1732(source, host)) == rejected
    assert bool(_errors_1732(source.replace("\r\n", "\n"), host)) == rejected


@pytest.mark.parametrize(
    ("name", "operator"),
    [
        ("print_plus", "+"), ("assign_plus", "+"), ("assign_minus", "-"), ("if_gt_then", ">"), ("paren_plus", "+"),
        ("paren_star", "*"), ("abs_plus", "+"), ("plus_before_else", "+"), ("plus_before_colon", "+"),
        ("twice_plus_comma", "+"), ("for_from_plus_to", "+"), ("for_to_plus_step", "+"), ("loop_until_gt", ">"),
        ("case_plus", "+"), ("twice_named_nothing", ":="), ("paren_not", "Not"), ("print_plus_semicolon", "+"),
    ],
)
def test_1732_operator_with_nothing_after_it(name: str, operator: str) -> None:
    source = _by_name_1732(name)
    found = _errors_1732(source)
    assert [d.code for d in found] == ["invalid-expression-syntax"]
    assert source[found[0].span.start : found[0].span.end] == operator
    assert found[0].message == f"'{operator}' has nothing after it. This is a VBE compile error: Syntax error."


@pytest.mark.parametrize(
    ("name", "operator"),
    [
        ("paren_leading_star", "*"), ("if_leading_gt", ">"), ("arg_leading_star", "*"), ("comma_leading_star", "*"),
        ("for_to_leading_star", "*"), ("case_leading_star", "*"), ("print_semicolon_leading_star", "*"),
    ],
)
def test_1732_operator_with_nothing_before_it(name: str, operator: str) -> None:
    found = _errors_1732(_by_name_1732(name))
    assert [d.code for d in found] == ["invalid-expression-syntax"]
    assert found[0].message == f"'{operator}' has nothing before it. This is a VBE compile error: Syntax error."


@pytest.mark.parametrize(
    ("name", "why"),
    [
        ("if_nothing_then", "'If' has no condition."), ("elseif_nothing_then", "'ElseIf' has no condition."),
        ("with_nothing", "'With' has nothing after it."), ("case_nothing", "'Case' has nothing after it."),
        ("select_nothing", "'Select Case' has nothing to test."), ("case_to_nothing", "'To' has nothing after it."),
    ],
)
def test_1732_line_that_tests_or_names_nothing(name: str, why: str) -> None:
    found = _errors_1732(_by_name_1732(name))
    assert [d.message for d in found] == [f"{why} This is a VBE compile error: Syntax error."]


def test_1732_declaration_says_what_the_vbe_says() -> None:
    def message(name: str) -> list[str]:
        return [f"{d.code}: {d.message}" for d in _errors_1732(_by_name_1732(name))]

    prefix = "unexpected-declaration-token: "
    assert message("const_plus") == [f"{prefix}'+' has nothing after it. This is a VBE compile error: Syntax error."]
    assert message("dim_bound_plus") == [f"{prefix}'+' has nothing after it. This is a VBE compile error: Syntax error."]
    expected = f"{prefix}'+' has nothing after it. This is a VBE compile error: Expected: expression."
    assert message("module_const_plus") == [expected]
    assert message("module_bound_plus_to") == [expected]
    assert message("module_optional_plus") == [expected]
    assert message("module_const_leading_star") == [
        f"{prefix}'*' has nothing before it. This is a VBE compile error: Expected: expression."
    ]


def test_1732_block_line_inside_inactive_if_arm_is_nothing() -> None:
    assert _errors_1732(_body_1732("#If Mac Then", "If n > Then", "End If", "n = 1 +", "#End If")) == []


def test_1732_comment_string_and_continued_line_are_left_alone() -> None:
    source = _body_1732("n = 1 ' +", 'Debug.Print "1 +"', "n = 1 + _", "    2", "If n > _", "    1 Then n = 2")
    assert _errors_1732(source) == []


def test_1732_first_of_two_on_a_line_and_each_line() -> None:
    source = _body_1732("n = (1 +) + (2 *)", "n = 2 -")
    assert [source[d.span.start : d.span.end] for d in _errors_1732(source)] == ["+", "-"]


def test_1732_if_that_jumps_needs_no_then() -> None:
    assert _errors_1732(_body_1732("If n = 1 GoTo Done", "If n = -1 GoTo Done Else GoTo 10", "10 n = 2", "Done:")) == []
    assert "if-missing-then" in [d.code for d in _errors_1732(_body_1732("If n = 1 GoSub Done", "Done:"))]
    assert "if-missing-then" in [d.code for d in _errors_1732(_body_1732("If n = 1 GoTo"))]
    assert "if-missing-then" in [d.code for d in _errors_1732(_body_1732("If n = 1 n = 2"))]


def test_1732_go_to_is_goto_and_calls_nothing() -> None:
    def codes(source: str) -> list[str]:
        options = AnalyzeModuleOptions(
            module_name="XlideOracleModule", module_kind=ModuleSymbolKind.STANDARD, known_procedures=frozenset()
        )
        return [d.code for d in analyze_module(source, options)]

    assert "unknown-call" not in codes(_body_1732("Go To Done", "Done:"))
    assert "unknown-call" in codes(_body_1732("Go 1"))


def test_1732_case_equals_is_a_select_arm() -> None:
    assert _errors_1732(_body_1732("Select Case n", "Case = 3", "Case > 5, < 0", "End Select")) == []


def test_1732_caret_ending_a_statement_after_a_name_is_its_type_character() -> None:
    assert _errors_1732(_body_1732("Dim big^", "big^ = 5", "Debug.Print big^", "Debug.Print big^; big^")) == []
    assert [d.code for d in _errors_1732(_body_1732("n = 2 ^"))] == ["invalid-expression-syntax"]


def test_1732_trailing_plus_is_reported_once_on_its_operator() -> None:
    # controlFlow.test.ts: a trailing `+` is reported once, on its operator.
    for source in [
        "Sub T()\n    x = 1 +\n    y = 2\nEnd Sub\n",
        "Sub T()\n    x = 1 +\nEnd Sub\n",
        "Sub T()\n    x = 1 +\nEnd Sub\nSub U()\n    y = 2\nEnd Sub\n",
    ]:
        hits = [d for d in analyze_module(source) if d.code == "invalid-expression-syntax"]
        assert len(hits) == 1
        assert source[hits[0].span.start : hits[0].span.end] == "+"


# 88f9f179: a bang access beside an operator is a member access
# (bangRightOperand1743.test.ts, the issue1743_* oracle cases).

_BANG_RULES = frozenset({"collection-operand", "object-default-value"})
_BANG_CASES = [case for case_id, case in CASES.items() if case_id.startswith("issue1743_")]


def test_1743_cases_cover_every_office_host() -> None:
    assert len(_BANG_CASES) == 228
    assert {case_id.split("_")[1] for case_id in CASES if case_id.startswith("issue1743_")} == {
        "excel", "word", "powerpoint", "access"
    }


@pytest.mark.parametrize("case", _BANG_CASES, ids=[case.id for case in _BANG_CASES])
def test_1743_bang_access_is_a_member_access(case: Any) -> None:
    # An Object read whole is a runtime error on a compile-only case, not a
    # false positive (oracle_support.accepted_case_constrains).
    if case.expected == "accepted":
        assert oracle_false_positives(case, tuple(_BANG_RULES)) == set()


def _bang_probe(line: str, declare: str) -> str:
    return "\r\n".join(
        ["Option Explicit", "", "Public Sub Probe()", "    Dim s As String", f"    {declare}", f"    {line}",
         "    Debug.Print s", "End Sub", ""]
    )


@pytest.mark.parametrize("host", list(_HOSTS))
def test_1743_collection_and_dictionary_read_by_key(host: str) -> None:
    def codes(source: str) -> set[str]:
        found = analyze_project([ModuleInput("XlideOracleModule", ModuleSymbolKind.STANDARD, source)], host=host)
        return {d.code for d in found["XlideOracleModule"]} & _BANG_RULES

    dictionary = 'Dim d As Object\r\n    Set d = CreateObject("Scripting.Dictionary")'
    for line in ['s = "x" & d!Key', 's = d!Key & "x"', 's = d!Key', 's = "x" & d("Key")']:
        assert codes(_bang_probe(line, dictionary)) == set(), line
    assert codes(_bang_probe('s = "x" & d', dictionary)) != set()
    for line in ['s = "x" & c!Key', 's = c!Key & "x"', 's = c!Key', 'If c!Key = "x" Then s = "y"']:
        assert codes(_bang_probe(line, "Dim c As New Collection")) == set(), line
    assert codes(_bang_probe('s = "x" & c', "Dim c As New Collection")) != set()


# 1d9ddd0e: a procedure header split across #If arms is declared
# (splitProcedureHeader1751.test.ts, the issue1751_* oracle cases).

_SPLIT_CASES = [case for case in _ORACLE if case["id"].startswith("issue1751_")]


def _split_errors(
    modules: list[ModuleInput], project_constants: dict[str, Any] | None = None, host: str = "excel"
) -> list[str]:
    found = analyze_project(
        modules,
        host=host,
        conditional_compilation=ConditionalCompilationEnvironment(project_constants=project_constants or {}),
    )
    return [
        f"{name}: {d.code}: {d.message}"
        for name, diagnostics in found.items()
        for d in diagnostics
        if d.severity is DiagnosticSeverity.ERROR
    ]


def _split_sources(sources: dict[str, list[str]], project_constants: dict[str, Any] | None = None) -> list[str]:
    modules = [
        ModuleInput(name, ModuleSymbolKind.STANDARD, "\r\n".join([*lines, ""])) for name, lines in sources.items()
    ]
    return _split_errors(modules, project_constants)


def _split(constant: list[str]) -> list[str]:
    return [
        "Option Explicit", *constant, "#If X Then", "Public Function F() As Long", "#Else",
        "Public Function F() As Integer", "#End If", "    F = 1", "End Function", "",
        "Public Sub UseIt()", "    Debug.Print TypeName(F)", "End Sub",
    ]


def test_1751_has_every_measured_case() -> None:
    assert len(_SPLIT_CASES) == 16


@pytest.mark.parametrize("case", _SPLIT_CASES, ids=[case["id"] for case in _SPLIT_CASES])
def test_1751_measured_split_header_compiles(case: dict[str, Any]) -> None:
    assert case["expected"] == "accepted"
    modules = [oracle_module_input(module) for module in case["modules"]]
    assert _split_errors(modules, host=case.get("host", "excel")) == []


def test_1751_declared_whichever_arm_is_live() -> None:
    assert _split_sources({"Module1": _split(["#Const X = True"])}) == []
    assert _split_sources({"Module1": _split(["#Const X = False"])}) == []
    assert _split_sources({"Module1": _split([])}, {"X": -1}) == []
    assert _split_sources({"Module1": _split([])}, {"X": 0}) == []


def _split_symbol(source: str) -> Any:
    symbols = build_module_symbols(
        "Module1",
        ModuleSymbolKind.STANDARD,
        source,
        BuildModuleSymbolsOptions(conditional_compilation=ConditionalCompilationEnvironment(project_constants={})),
    )
    return next(symbol for symbol in symbols.all if symbol.name == "F")


def test_1751_declared_when_an_elseif_arm_is_live() -> None:
    source = [
        "Option Explicit", "#Const X = 0", "#Const Y = 1", "#If X Then", "Public Function F() As Long",
        "#ElseIf Y Then", "Public Function F() As Integer", "#Else", "Public Function F() As String", "#End If",
        "    F = 1", "End Function", "", "Public Sub UseIt()", "    Debug.Print F", "End Sub",
    ]
    assert _split_sources({"Module1": source}) == []
    assert _split_symbol("\r\n".join([*source, ""])).as_type == "Integer"


def test_1751_takes_the_live_headers_signature() -> None:
    source = "\r\n".join([*_split(["#Const X = False"]), ""])
    symbol = _split_symbol(source)
    assert symbol.as_type == "Integer"
    assert symbol.name_span.start == source.index("Function F() As Integer") + len("Function ")


def test_1751_declares_a_sub_split_the_same_way_and_its_parameters() -> None:
    source = [
        "Option Explicit", "#Const X = False", "#If X Then", "Public Sub S(ByVal a As Long)", "#Else",
        "Public Sub S(ByVal b As Integer)", "#End If", "    Debug.Print b", "End Sub", "",
        "Public Sub UseIt()", "    S 1", "End Sub",
    ]
    assert _split_sources({"Module1": source}) == []


def test_1751_declared_to_another_module() -> None:
    assert _split_sources({
        "Module1": _split(["#Const X = False"])[:10],
        "Module2": ["Option Explicit", "Public Sub Other()", "    Debug.Print F", "End Sub"],
    }) == []


def test_1751_still_reports_a_use_no_arm_declares() -> None:
    source = [
        "Option Explicit", "#Const X = 0", "#If X Then", "Public Function F() As Long", "    F = 1",
        "End Function", "#End If", "", "Public Sub UseIt()", "    Debug.Print F", "End Sub",
    ]
    assert "'F'" in "\n".join(_split_sources({"Module1": source}))


# ccf167af: a call with a type-declaration character is a call
# (typeCharacterCalls1752.test.ts, the issue1752_* oracle cases).

_CHARACTER_CASES = [case for case in _ORACLE if case["id"].startswith("issue1752_")]


def _character_errors(case: dict[str, Any]) -> list[str]:
    modules = [oracle_module_input(module) for module in case["modules"]]
    return _split_errors(modules, host=case.get("host", "excel"))


def test_1752_has_every_measured_case() -> None:
    assert len(_CHARACTER_CASES) == 84


@pytest.mark.parametrize("case", _CHARACTER_CASES, ids=[case["id"] for case in _CHARACTER_CASES])
def test_1752_agrees_with_the_vbe(case: dict[str, Any]) -> None:
    found = _character_errors(case)
    if case["expected"] == "accepted":
        assert found == []
    else:
        assert len(found) == 1, "\n".join(found)


@pytest.mark.parametrize(
    ("case_id", "error"),
    [
        ("issue1752_excel_call_long_on_double", "Type-declaration character does not match declared data type"),
        ("issue1752_excel_call_string_on_untyped", "Type-declaration character does not match declared data type"),
        ("issue1752_excel_read_double_no_args", "Argument not optional"),
        ("issue1752_excel_call_double_too_few", "Argument not optional"),
        ("issue1752_excel_call_double_too_many", "Wrong number of arguments"),
        ("issue1752_excel_string_local_indexed_with_character", "Expected array"),
    ],
)
def test_1752_names_the_error_the_vbe_gives(case_id: str, error: str) -> None:
    case = next(case for case in _CHARACTER_CASES if case["id"] == case_id)
    assert error in _character_errors(case)[0]
