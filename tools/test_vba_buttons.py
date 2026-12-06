"""Static consistency of the button suite (tests/modules/TEST_Buttons.bas).

The suite runs only in Excel. These tests check, without Excel, what its
source can show: that its expected counts equal the cases and assertions it
contains, that every case runs once, in order, with a well-formed unique
identifier and puts silent mode, the application state and the active sheet
back when it fails, that each case's stated assertion count is right, that
the documented passing RESULT line matches, and that the sheets, shapes and
macros it looks for are the ones the template builder writes.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path

from test_template_buttons import (
    COMMAND_SHEETS,
    COMMANDS,
    HELP,
    HELP_LEFT_PX,
    HELP_TOP_PX,
    TAB_ORDER,
)
from test_vba_harness import CASE_ID, constant, procedures, source

ROOT = Path(__file__).resolve().parents[1]
BUTTONS = ROOT / "tests/modules/TEST_Buttons.bas"
MAIN = ROOT / "src/workbook/M_Main.bas"
SYNC = ROOT / "tools/Sync-KSFT-VBA.ps1"
ASSERT = re.compile(r"TEST_Harness\.Assert\w+ ")


def string_constant(text: str, name: str) -> str:
    """Value of a Private Const string, with its continuation lines joined."""
    match = re.search(rf"Const {name}\s+As String\s*=\s*((?:[^\r\n]*_\r?\n)*[^\r\n]*)", text)
    assert match, name
    return "".join(re.findall(r'"([^"]*)"', match.group(1)))


class ButtonSuiteTest(unittest.TestCase):
    text = source(BUTTONS)
    bodies = procedures(text)
    cases = {name: body for name, body in bodies.items() if name.startswith("Case")}

    def test_runner_calls_every_case_once_in_order(self) -> None:
        called = re.findall(r"^\s+(Case\w+)$", self.bodies["RunSuite"], re.M)
        self.assertEqual(called, list(self.cases))
        self.assertEqual(len(called), len(set(called)))

    def test_each_case_begins_once_with_a_unique_identifier(self) -> None:
        identifiers = []
        for name, body in self.cases.items():
            begun = re.findall(r'TEST_Harness\.BeginCase "([^"]+)"', body)
            self.assertEqual(len(begun), 1, name)
            self.assertRegex(begun[0], CASE_ID)
            self.assertIn("TEST_Harness.RecordCaseError", body, name)
            identifiers += begun
        self.assertEqual(len(identifiers), len(set(identifiers)))

    def test_a_failing_case_records_its_error_first_then_puts_everything_back(self) -> None:
        for name, body in self.cases.items():
            handler = body.split("CaseFailed:", 1)[1]
            # RecordCaseError reads the live Err object: nothing, not even On Error Resume Next, comes before it
            self.assertLess(
                handler.index("RecordCaseError"), handler.index("On Error Resume Next"), name
            )
            self.assertLess(
                handler.index("RecordCaseError"), handler.index("RestoreWorkbook"), name
            )
        restore = self.bodies["RestoreWorkbook"]
        for needed in (
            "M_Main.gSilent = False",
            "Application.Calculation",
            "Application.EnableEvents",
            "Application.ScreenUpdating",
            "mStartSheet.Activate",
        ):
            self.assertIn(needed, restore)

    def test_expected_counts_match_the_source(self) -> None:
        assertions = sum(len(ASSERT.findall(body)) for body in self.cases.values())
        self.assertEqual(constant(self.text, "EXPECTED_CASES"), len(self.cases))
        self.assertEqual(constant(self.text, "EXPECTED_ASSERTIONS"), assertions)

    def test_documented_assertion_counts_per_case(self) -> None:
        for name, body in self.cases.items():
            stated = re.search(r"(\d+) assertions?\.", body)
            self.assertIsNotNone(stated, name)
            assert stated is not None
            self.assertEqual(int(stated.group(1)), len(ASSERT.findall(body)), name)

    def test_documented_passing_line(self) -> None:
        cases = constant(self.text, "EXPECTED_CASES")
        assertions = constant(self.text, "EXPECTED_ASSERTIONS")
        self.assertIn(
            f"cases={cases}; assertions={assertions}; failures=0; cleanup=PASS; recovery=NONE",
            " ".join(re.sub(r"\n'\s*", " ", self.bodies["RunButtonTests"]).split()),
        )

    def test_every_click_is_made_in_silent_mode_with_the_sheet_active(self) -> None:
        click = self.bodies["ClickButton"]
        self.assertLess(
            click.index("Sheet.Activate"), click.index("Application.Run Button.OnAction")
        )
        for name in (
            "CaseClickRunButton",
            "CaseClickValidateButton",
            "CaseClickClearButton",
            "CaseClickHelpButton",
        ):
            body = self.cases[name]
            self.assertLess(
                body.index("M_Main.gSilent = True"), body.index("ClickButton Sheet, Button"), name
            )

    def test_the_sheets_are_the_template_sheets_in_tab_order(self) -> None:
        self.assertEqual(string_constant(self.text, "HELP_SHEETS").split(","), list(TAB_ORDER))
        self.assertEqual(
            string_constant(self.text, "COMMAND_SHEETS").split(","), list(COMMAND_SHEETS)
        )

    def test_the_shapes_and_macros_are_those_the_builder_writes(self) -> None:
        names = string_constant(self.text, "COMMAND_BUTTONS").split(",")
        macros = string_constant(self.text, "COMMAND_MACROS").split(",")
        self.assertEqual(len(names), len(macros))
        written = {name: macro for name, macro, *_ in COMMANDS}
        for name, macro in zip(names, macros):
            self.assertEqual(written.get(name), macro, name)
        self.assertEqual(string_constant(self.text, "HELP_BUTTON"), HELP[0])
        self.assertEqual(string_constant(self.text, "HELP_MACRO"), HELP[1])
        main = source(MAIN)
        for macro in macros + [string_constant(self.text, "HELP_MACRO")]:
            self.assertRegex(main, rf"Public Sub {macro}\(\)")

    def test_the_fixed_place_of_help_is_the_one_the_builder_writes(self) -> None:
        # The template draws in pixels at 96 dpi; the shape is read back in points
        for name, pixels in (("HELP_LEFT_POINTS", HELP_LEFT_PX), ("HELP_TOP_POINTS", HELP_TOP_PX)):
            match = re.search(rf"Const {name}\s+As Double\s*=\s*([\d.]+)", self.text)
            self.assertIsNotNone(match, name)
            assert match is not None
            self.assertAlmostEqual(float(match.group(1)), pixels * 0.75, places=2, msg=name)

    def test_the_build_binds_the_shapes_to_the_workbook_before_it_saves(self) -> None:
        # The template is opened without a VBA project, so "[0]!Macro" stays an unresolved reference to "0.xlsx"
        # until the modules are in: the sync script assigns every macro again, qualified, before the save
        sync = SYNC.read_text(encoding="utf-8-sig")
        self.assertIn("function Set-ShapeMacros", sync)
        self.assertIn("$shape.GroupItems", sync)
        main = sync[sync.index("foreach ($file in $sourceFiles)") :]
        self.assertLess(
            main.index("Set-ShapeMacros -Workbook $workbook"), main.index("$workbook.Save()")
        )
        self.assertLess(
            main.index("Sync-VbaSource -VBProject $vbProject"),
            main.index("Set-ShapeMacros -Workbook"),
        )
        for case in ("CaseHelpOnEverySheet", "CaseCommandsInGroups"):
            self.assertIn("BoundHere(Button)", self.cases[case], case)

    def test_the_clicked_buttons_are_on_the_sheets_the_template_gives_them(self) -> None:
        for case, sheet, button in (
            ("CaseClickRunButton", "Results", "btn_RunSFT"),
            ("CaseClickValidateButton", "Transactions", "btn_ValidateInputs"),
            ("CaseClickClearButton", "NettingSets", "btn_ClearOutputs"),
        ):
            self.assertIn(f'FindSheet("{sheet}")', self.cases[case], case)
            self.assertIn(f'"{button}"', self.cases[case], case)
            self.assertIn(button, string_constant(self.text, "COMMAND_BUTTONS"))


if __name__ == "__main__":
    unittest.main()
