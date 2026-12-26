#!/usr/bin/env python3
"""Tests of check_vba_core.py: src/core never touches Excel (#249)."""

from __future__ import annotations

import contextlib
import io
import unittest

import check_vba_core
from test_check_vba import repository, run_check

HOST = '''Attribute VB_Name = "M_Host"
Option Explicit
Option Private Module
Public Function SheetValue(ByVal Name As String) As Variant
End Function
Private Function Hidden() As Long
End Function
'''

FACADE = '''Attribute VB_Name = "SFT_Facade"
Option Explicit
Public Function SFT_Value() As Double
End Function
'''


def core(body: str) -> dict[str, str | bytes]:
    """One core module holding ``body``, beside a workbook module and a facade module."""
    source = f'Attribute VB_Name = "CORE_Fixture"\nOption Explicit\nOption Private Module\n{body}'
    return {"src/core/CORE_Fixture.bas": source, "src/workbook/M_Host.bas": HOST,
            "src/modules/SFT_Facade.bas": FACADE}


VALID = {
    "arrays-and-collections": "Public Function Total(ByRef Block As Variant) As Double\n"
                              "    Dim Names As Collection\n    Set Names = New Collection\n"
                              "    Total = UBound(Block, 1) + Names.Count\nEnd Function\n",
    "names-in-comments-and-strings": "Private Sub Note()\n    'Writes no Worksheet, Range or ThisWorkbook\n"
                                     "    Debug.Print \"Worksheet error value in: Range\"\nEnd Sub\n",
    "own-procedure-named-like-a-host-one": "Private Function SheetValue() As Long\nEnd Function\n"
                                           "Private Sub Use()\n    Debug.Print SheetValue()\nEnd Sub\n",
    "private-host-procedure-name": "Private Sub Use()\n    Dim Hidden As Long\nEnd Sub\n",
    "parameter-named-like-a-host-procedure": "Private Function Echo(ByVal SheetValue As Double) As Double\n"
                                             "    Echo = SheetValue\nEnd Function\n",
    "local-named-like-a-host-procedure": "Private Sub Use()\n    Dim Total As Double, SheetValue As Double\n"
                                         "    Total = SheetValue\nEnd Sub\n",
    "brackets-only-in-strings": "Private Sub Use()\n    Debug.Print \"outside [0, 1]\"\nEnd Sub\n",
    "type-field-named-like-a-host-procedure": "Private Type Record\n    SheetValue As Double\nEnd Type\n",
    "enum-member-named-like-a-host-procedure": "Private Enum Kind\n    SheetValue = 1\nEnd Enum\n"
                                               "Private Sub Use()\n    Debug.Print SheetValue\nEnd Sub\n",
    "type-fields-named-rows-and-columns": "Private Type Grid\n    Rows As Long\n    Columns As Long\nEnd Type\n",
    "identifier-containing-a-name": "Private Sub Use()\n    Dim RangeCount As Long\n    Dim Rows As Long\nEnd Sub\n",
}

INVALID = {
    "worksheet-variable": ("Private Sub Use()\n    Dim Sheet As Worksheet\nEnd Sub\n",
                           "names the Excel object 'Worksheet'"),
    "range-parameter": ("Private Sub Use(ByVal Cell As Range)\nEnd Sub\n", "names the Excel object 'Range'"),
    "this-workbook": ("Private Sub Use()\n    Debug.Print ThisWorkbook.Name\nEnd Sub\n",
                      "names the Excel object 'ThisWorkbook'"),
    "application": ("Private Sub Use()\n    Application.ScreenUpdating = False\nEnd Sub\n",
                    "names the Excel object 'Application'"),
    "range-member": ("Private Sub Use(ByVal Cell As Object)\n    Debug.Print Cell.Offset(1, 0).Value2\nEnd Sub\n",
                     "reads the Range member '.Offset'"),
    "excel-constant": ("Private Function Use() As Variant\n    Use = CVErr(xlErrNum)\nEnd Function\n",
                       "names the Excel constant 'xlErrNum'"),
    "excel-constant-lowercase": ("Private Function Use() As Variant\n    Use = CVErr(xlerrnum)\nEnd Function\n",
                                 "names the Excel constant 'xlerrnum'"),
    "library-qualified-type": ("Private Sub Use(ByVal Cell As Excel.Range)\nEnd Sub\n",
                               "names the Excel object 'Excel'"),
    "library-qualified-application": ("Private Sub Use()\n    Excel.Application.ScreenUpdating = False\nEnd Sub\n",
                                      "names the Excel object 'Excel'"),
    "bracket-cell": ("Private Sub Use()\n    [A1] = 1\nEnd Sub\n",
                     "evaluates a [...] expression on the worksheet"),
    "bracket-range": ("Private Sub Use()\n    Debug.Print [A1:B2].Rows.Count\nEnd Sub\n",
                      "evaluates a [...] expression on the worksheet"),
    "late-bound-range": ("Private Sub Use(ByVal Host As Object)\n    Debug.Print Host.Range(\"A1\").Value\nEnd Sub\n",
                         "reads the Range member '.Range'"),
    "late-bound-cells": ("Private Sub Use(ByVal Host As Object)\n    Debug.Print Host.Cells(1, 1).Value\nEnd Sub\n",
                         "reads the Range member '.Cells'"),
    "local-name-does-not-cover-another-procedure": (
        "Private Function Echo(ByVal SheetValue As Double) As Double\n    Echo = SheetValue\nEnd Function\n"
        "Private Sub Use()\n    Debug.Print SheetValue(\"A1\")\nEnd Sub\n",
        "calls M_Host.SheetValue, outside src/core"),
    "type-field-does-not-shadow": (
        "Private Type Record\n    SheetValue As Double\nEnd Type\n"
        "Private Sub Use()\n    Debug.Print SheetValue(\"A1\")\nEnd Sub\n",
        "calls M_Host.SheetValue, outside src/core"),
    "global-rows": ("Private Sub Use()\n    Rows(1).Hidden = True\nEnd Sub\n", "names the Excel object 'Rows'"),
    "global-columns": ("Private Sub Use()\n    Columns(1).ColumnWidth = 10\nEnd Sub\n",
                       "names the Excel object 'Columns'"),
    "global-evaluate": ("Private Sub Use()\n    Debug.Print Evaluate(\"A1\")\nEnd Sub\n",
                        "names the Excel object 'Evaluate'"),
    "type-field-of-an-excel-type": ("Private Type Record\n    Cell As Range\nEnd Type\n",
                                    "names the Excel object 'Range'"),
    "late-bound-evaluate": ("Private Sub Use(ByVal Host As Object)\n    Debug.Print Host.Evaluate(\"A1\")\nEnd Sub\n",
                            "reads the Range member '.Evaluate'"),
    "with-block-evaluate": ("Private Sub Use(ByVal Host As Object)\n    With Host\n        Debug.Print .Evaluate(\"A1\")\n"
                            "    End With\nEnd Sub\n", "reads the Range member '.Evaluate'"),
    "commented-signature-is-not-a-procedure": (
        "' Old version: _\nPublic Function SheetValue() As Variant\nPrivate Sub Use()\n"
        "    Debug.Print SheetValue(\"A1\")\nEnd Sub\n",
        "calls M_Host.SheetValue, outside src/core"),
    "qualified-host-call": ("Private Sub Use()\n    Debug.Print M_Host.SheetValue(\"A\")\nEnd Sub\n",
                            "calls into M_Host, outside src/core"),
    "unqualified-host-call": ("Private Sub Use()\n    Debug.Print SheetValue(\"A\")\nEnd Sub\n",
                              "calls M_Host.SheetValue, outside src/core"),
    "facade-call": ("Private Sub Use()\n    Debug.Print SFT_Facade.SFT_Value()\nEnd Sub\n",
                    "calls into SFT_Facade, outside src/core"),
}


class CoreTest(unittest.TestCase):
    def test_valid_fixtures_pass(self) -> None:
        for name, body in VALID.items():
            with self.subTest(name=name):
                self.assertEqual(run_check(check_vba_core.check, core(body)), [])

    def test_invalid_fixtures_fail(self) -> None:
        for name, (body, text) in INVALID.items():
            with self.subTest(name=name):
                findings = run_check(check_vba_core.check, core(body))
                self.assertTrue(any(text in item and "src/core/CORE_Fixture.bas:" in item
                                    for item in findings), findings)

    def test_a_commented_host_signature_is_not_a_procedure(self) -> None:
        files = core("Private Function Root() As Double\n    Root = Sqr(4)\nEnd Function\n")
        files["src/workbook/M_Host.bas"] = HOST + "' Old version: _\nPublic Function Sqr(ByVal Value As Double) As Double\n"
        self.assertEqual(run_check(check_vba_core.check, files), [])

    def test_a_workbook_module_may_touch_excel(self) -> None:
        files = core("Private Sub Use()\nEnd Sub\n")
        files["src/workbook/M_Host.bas"] = HOST + "Private Sub Draw()\n    Dim Sheet As Worksheet\nEnd Sub\n"
        self.assertEqual(run_check(check_vba_core.check, files), [])

    def test_main_reports_pass_and_fail(self) -> None:
        for body, expected in (("Private Sub Use()\nEnd Sub\n", 0),
                               ("Private Sub Use()\n    Dim Cell As Range\nEnd Sub\n", 1)):
            with repository(core(body)) as root, contextlib.redirect_stdout(io.StringIO()) as output:
                self.assertEqual(check_vba_core.main(["--root", str(root)]), expected)
                verdict = output.getvalue().splitlines()[-1]
                self.assertIn("PASS" if expected == 0 else "FAIL", verdict)
                self.assertIn("1 component(s) of src/core", verdict)

    def test_the_repository_passes(self) -> None:
        findings, components = check_vba_core.check(check_vba_core.ROOT)
        self.assertEqual([str(item) for item in findings], [])
        self.assertGreater(components, 0)


if __name__ == "__main__":
    unittest.main()
