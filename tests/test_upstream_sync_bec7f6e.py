"""Direct tests for rules and fixes synced from XLIDE b3f91bd..bec7f6e."""

from __future__ import annotations

from pyvbaanalysis.diagnostics import analyze_module


def _codes(source: str) -> set[str]:
    return {d.code for d in analyze_module(source)}


def test_unused_label_fires_and_referenced_label_silent() -> None:
    unused = "Option Explicit\nSub S()\nDone:\n    Exit Sub\nEnd Sub\n"
    assert "unused-label" in _codes(unused)

    used_goto = "Option Explicit\nSub S()\n    GoTo Done\nDone:\nEnd Sub\n"
    assert "unused-label" not in _codes(used_goto)

    used_on_error = "Option Explicit\nSub S()\n    On Error GoTo Handler\n    Exit Sub\nHandler:\nEnd Sub\n"
    assert "unused-label" not in _codes(used_on_error)


def test_empty_string_literal_fires_and_controls_silent() -> None:
    fires = 'Option Explicit\nSub S()\n    Dim s As String\n    s = ""\nEnd Sub\n'
    assert "empty-string-literal" in _codes(fires)

    vb_null = "Option Explicit\nSub S()\n    Dim s As String\n    s = vbNullString\nEnd Sub\n"
    assert "empty-string-literal" not in _codes(vb_null)

    str_ptr = 'Option Explicit\nSub S()\n    Dim p As LongPtr\n    p = StrPtr("")\nEnd Sub\n'
    assert "empty-string-literal" not in _codes(str_ptr)


def test_rubberduck_entrypoint_suppresses_unused_procedure() -> None:
    plain = "Option Explicit\nPrivate Sub MacroEntry()\nEnd Sub\n"
    assert "unused-procedure" in _codes(plain)

    annotated = "Option Explicit\n'@EntryPoint\nPrivate Sub MacroEntry()\nEnd Sub\n"
    assert "unused-procedure" not in _codes(annotated)


def test_vbe7_runtime_parameter_types() -> None:
    overflow = "Option Explicit\nFunction Main() As Variant\n    Main = MonthName(1E10)\nEnd Function\n"
    assert "argument-type-mismatch" in _codes(overflow)

    valid = "Option Explicit\nFunction Main() As Variant\n    Main = MonthName(1)\nEnd Function\n"
    assert "argument-type-mismatch" not in _codes(valid)


def test_bare_expression_call_missing_required_argument() -> None:
    missing = (
        "Option Explicit\n"
        "Function NeedsOne(ByVal x As Long) As Long\n    NeedsOne = x\nEnd Function\n"
        "Sub S()\n    Dim y As Long\n    y = NeedsOne\nEnd Sub\n"
    )
    assert "argument-count" in _codes(missing)

    supplied = (
        "Option Explicit\n"
        "Function NeedsOne(ByVal x As Long) As Long\n    NeedsOne = x\nEnd Function\n"
        "Sub S()\n    Dim y As Long\n    y = NeedsOne(1)\nEnd Sub\n"
    )
    assert "argument-count" not in _codes(supplied)
