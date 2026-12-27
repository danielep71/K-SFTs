#!/usr/bin/env python3
"""Tests of check_codes.py: every Checks line names a listed code (#373)."""

from __future__ import annotations

import contextlib
import io
import unittest

import check_codes
from test_check_vba import repository, run_check

CONFIG = '''Attribute VB_Name = "CORE_Config"
Option Explicit
    Public Const CK_NCOLS       As Long = 8     'Checks
    Public Const CK_CODE        As Long = 6     'Code
    Public Const CK_FIELD       As Long = 7     'Field
    Public Const CK_ORIGIN      As Long = 8     'Origin
'''

ENGINE = '''Attribute VB_Name = "CORE_Engine"
Option Explicit
Public Sub LogMsg(ByVal Code As String, ByVal Field As String, ByVal Origin As String, _
    ByVal Severity As String, ByVal SheetName As String, ByVal Reference As String, ByVal Message As String)
End Sub
Private Sub NsError(ByVal Code As String, ByVal Field As String, ByVal Origin As String, _
    ByVal NsIndex As Long, ByVal Message As String)
    LogMsg Code, Field, Origin, SEV_ERROR, SH_NS, "", Message & " - exposure withheld."
End Sub
Private Sub ReadRow()
    Const PROC_NAME As String = "CORE_Engine.ReadRow"
    'The code is not "NS-GHOST": comments and strings are not calls
    NsError "NS-FLAG", "Margin disputes", PROC_NAME, 1, "Margin disputes must be Y or N"
    LogMsg "NS-SCRA-IGNORED", "SCRA grade", PROC_NAME, SEV_WARN, SH_NS, "A", _
        "SCRA grade ignored."
End Sub
'''

HOST = '''Attribute VB_Name = "M_Host"
Option Explicit
Private Sub Run()
    Const PROC_NAME As String = "M_Host.Run"
    CORE_Engine.LogMsg "RUN-ERROR", vbNullString, PROC_NAME, SEV_ERROR, "", "", "Run stopped."
End Sub
Private Sub Bank()
    Const PROC_NAME As String = "M_Host.Bank"
    Block(1, CK_CODE) = "BANK-LOAD"
End Sub
'''

CATALOGUE = """# Codes

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `NS-FLAG` | ERROR | the flag | A flag is not Y or N. | Enter Y or N. |
| `NS-SCRA-IGNORED` | WARNING | `SCRA grade` | Ignored. | Clear it. |
| `RUN-ERROR` | ERROR | | Stopped. | Correct the cause. |
| `BANK-LOAD` | INFO | | Loaded. | Nothing. |
"""

VALID: dict[str, str | bytes] = {"src/core/CORE_Config.bas": CONFIG, "src/core/CORE_Engine.bas": ENGINE,
                                 "src/workbook/M_Host.bas": HOST, "docs/CHECK_CODES.md": CATALOGUE}


def changed(path: str, old: str, new: str) -> dict[str, str | bytes]:
    text = VALID[path]
    assert isinstance(text, str) and old in text, (path, old)
    return {**VALID, path: text.replace(old, new, 1)}


INVALID = {
    "unlisted-code": (changed("src/core/CORE_Engine.bas", '"NS-FLAG", "Margin', '"NS-FLAGS", "Margin'),
                      "src/core/CORE_Engine.bas:13: NS-FLAGS is not listed in docs/CHECK_CODES.md"),
    "unused-code": (changed("src/workbook/M_Host.bas", '"BANK-LOAD"', '"NS-FLAG"'),
                    "docs/CHECK_CODES.md: BANK-LOAD is listed but no line raises it"),
    "dynamic-code": (changed("src/core/CORE_Engine.bas", 'NsError "NS-FLAG"', "NsError Code"),
                     "NsError: the code must be a literal, not Code"),
    "no-code": (changed("src/core/CORE_Engine.bas", 'NsError "NS-FLAG", "Margin disputes", PROC_NAME, ',
                        "NsError "),
                "src/core/CORE_Engine.bas:13: NsError needs a code, a field and an origin first"),
    "origin-not-proc-name": (changed("src/core/CORE_Engine.bas", '"SCRA grade", PROC_NAME', '"SCRA grade", "X"'),
                             "NS-SCRA-IGNORED: the origin must be PROC_NAME, not \"X\""),
    "wrong-severity-continued-line": (changed("src/core/CORE_Engine.bas", "PROC_NAME, SEV_WARN", "PROC_NAME, SEV_INFO"),
                                      "src/core/CORE_Engine.bas:14: NS-SCRA-IGNORED is raised as INFO, "
                                      "listed as WARNING"),
    "severity-not-a-constant": (changed("src/workbook/M_Host.bas", "SEV_ERROR", "Level"),
                                "RUN-ERROR: the severity must be SEV_ERROR, SEV_WARN or SEV_INFO"),
    "wrapper-outside-engine": (changed("src/workbook/M_Host.bas", '"RUN-ERROR", vbNullString, PROC_NAME',
                                       "Code, Field, Origin"),
                               "LogMsg: the code must be a literal, not Code"),
    "wrapper-drops-field": (changed("src/core/CORE_Engine.bas", "LogMsg Code, Field, Origin",
                                    "LogMsg Code, vbNullString, Origin"),
                            "NsError must pass on Code, Field and Origin"),
    "assigned-code-not-literal": (changed("src/workbook/M_Host.bas", '= "BANK-LOAD"', "= Kind"),
                                  "a CK_CODE cell must be set to a literal code"),
    "listed-twice": (changed("docs/CHECK_CODES.md", "| `BANK-LOAD` |", "| `RUN-ERROR` | ERROR | | Again. | - |\n"
                                                                     "| `BANK-LOAD` |"),
                     "docs/CHECK_CODES.md:8: RUN-ERROR is listed twice"),
    "bad-severity": (changed("docs/CHECK_CODES.md", "| `BANK-LOAD` | INFO", "| `BANK-LOAD` | NOTE"),
                     "BANK-LOAD: severity 'NOTE' is not ERROR, WARNING or INFO"),
    "not-a-code": (changed("docs/CHECK_CODES.md", "| `BANK-LOAD` |", "| `bank load` |"),
                   "'bank load' is not a code"),
    "five-columns": (changed("src/core/CORE_Config.bas", "CK_NCOLS       As Long = 8", "CK_NCOLS       As Long = 5"),
                     "src/core/CORE_Config.bas: CK_NCOLS must be 8, not 5"),
    "no-field-column": (changed("src/core/CORE_Config.bas", "    Public Const CK_FIELD       As Long = 7     'Field\n",
                                ""),
                        "src/core/CORE_Config.bas: CK_FIELD must be 7, not missing"),
}


class CodesTest(unittest.TestCase):
    def test_valid_fixture_passes(self) -> None:
        self.assertEqual(run_check(check_codes.check, VALID), [])

    def test_invalid_fixtures_fail(self) -> None:
        for name, (files, text) in INVALID.items():
            with self.subTest(name=name):
                findings = run_check(check_codes.check, files)
                self.assertTrue(any(text in item for item in findings), findings)

    def test_a_missing_catalogue_is_reported(self) -> None:
        files = {key: value for key, value in VALID.items() if key != "docs/CHECK_CODES.md"}
        self.assertEqual(run_check(check_codes.check, files),
                         ["docs/CHECK_CODES.md: the catalogue of Checks codes is missing"])

    def test_a_call_with_brackets_and_a_qualified_name_is_read(self) -> None:
        files = changed("src/core/CORE_Engine.bas", '    NsError "NS-FLAG", "Margin disputes", PROC_NAME, 1, '
                                                     '"Margin disputes must be Y or N"',
                        '    Call CORE_Engine.NsError("NS-FLAG", "Margin disputes", PROC_NAME, 1, Txt("a, b"))')
        self.assertEqual(run_check(check_codes.check, files), [])

    def test_two_statements_on_one_line_are_both_read(self) -> None:
        files = changed("src/workbook/M_Host.bas", '    Block(1, CK_CODE) = "BANK-LOAD"',
                        '    Block(1, 1) = SEV_INFO: Block(1, CK_CODE) = "BANK-LOAD"')
        self.assertEqual(run_check(check_codes.check, files), [])

    def test_the_repository_passes(self) -> None:
        findings, listed, written = check_codes.check(check_codes.ROOT)
        self.assertEqual(findings, [])
        self.assertGreater(listed, 100)
        self.assertGreaterEqual(written, listed)

    def test_main_reports_pass_and_fail(self) -> None:
        for files, expected in ((VALID, 0), (INVALID["unused-code"][0], 1)):
            with self.subTest(expected=expected), repository(files) as root, \
                    contextlib.redirect_stdout(io.StringIO()) as output:
                self.assertEqual(check_codes.main(["--root", str(root)]), expected)
                self.assertIn("check-codes: " + ("PASS" if expected == 0 else "FAIL"), output.getvalue())


if __name__ == "__main__":
    unittest.main()
