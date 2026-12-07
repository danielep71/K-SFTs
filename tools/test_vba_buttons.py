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

import navigation_bar
import test_ribbon_contract as ribbon
from test_template_buttons import (
    BANK_COMMANDS,
    COMMANDS,
    HELP,
    HELP_LEFT_PX,
    HELP_TOP_PX,
    RUN_SHEETS,
    TAB_ORDER,
)
from test_vba_harness import CASE_ID, constant, procedures, source

ROOT = Path(__file__).resolve().parents[1]
BUTTONS = ROOT / "tests/modules/TEST_Buttons.bas"
MAIN = ROOT / "src/workbook/M_Main.bas"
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
        self.assertLess(click.index("Sheet.Activate"), click.index("        Application.Run "))
        # OnAction reads "[0]!Macro", which Application.Run takes for a workbook "0.xlsx": run the name, qualified
        self.assertNotIn("        Application.Run Button.OnAction", click)
        self.assertIn("ThisWorkbook.Name", click)
        self.assertIn(
            "ProcedureOf(Button)", click
        )  # the module of the assignment is kept, not stripped
        self.assertNotIn("MacroOf(Button)", click)
        # a shape bound to another workbook is refused, never run as this workbook's macro
        self.assertLess(
            click.index("Not BoundHere(Button)"), click.index("        Application.Run ")
        )
        for case in ("CaseHelpOnEverySheet", "CaseCommandsInGroups"):
            self.assertIn("BoundHere(Button)", self.cases[case], case)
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
            string_constant(self.text, "COMMAND_SHEETS").split(","), list(RUN_SHEETS)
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

    def test_every_button_macro_shows_the_press_before_its_operation(self) -> None:
        main = procedures(source(MAIN))
        for name, operation in (
            ("RunSFT", "ExecuteOperation OP_RUN"),
            ("ValidateInputs", "ExecuteOperation OP_VALIDATE"),
            ("ClearOutputs", "ExecuteOperation OP_CLEAR"),
            ("ShowSheetHelp", "If gSilent Then"),
        ):
            code = [
                line.strip() for line in main[name].splitlines() if not line.strip().startswith("'")
            ]
            self.assertIn("PressFeedback", code, name)
            self.assertLess(
                code.index("PressFeedback"),
                next(i for i, c in enumerate(code) if c.startswith(operation)),
                name,
            )

    def test_the_press_is_two_pixels_and_is_skipped_in_silent_mode(self) -> None:
        main_text = source(MAIN)
        main = procedures(main_text)
        offset = re.search(r"Const PRESS_OFFSET_POINTS\s+As Double\s*=\s*([\d.]+)", main_text)
        assert offset is not None
        self.assertAlmostEqual(float(offset.group(1)), 2 * 0.75)  # 2 px at 96 dpi
        text_offset = re.search(r"Const PRESS_OFFSET_POINTS\s+As Double\s*=\s*([\d.]+)", self.text)
        assert text_offset is not None
        self.assertEqual(float(offset.group(1)), float(text_offset.group(1)))
        feedback = main["PressFeedback"]
        self.assertIn("If Not gSilent Then", feedback)
        self.assertIn(
            "On Error GoTo FeedbackFailed", feedback
        )  # the feedback never stops an operation
        self.assertLess(
            feedback.index("ReleaseShape"), feedback.index("FeedbackFailed:")
        )  # normal path releases
        self.assertIn(
            "ReleaseShape", feedback.split("FeedbackFailed:", 1)[1]
        )  # the failure path releases too
        self.assertIn("Application.Caller", main["ClickedShape"])
        # a message box opened at once (Help) must not appear over a shape still drawn pressed
        released = feedback[feedback.index("                ReleaseShape") :]
        self.assertLess(
            released.index("Application.ScreenRefresh"), released.index("Hold PRESS_REDRAW_SECONDS")
        )

    def test_help_opens_after_the_macro_has_returned_unless_silent(self) -> None:
        # a message box opened inside the macro that moved the button stayed over a button still drawn pressed
        main = procedures(source(MAIN))
        code = main["ShowSheetHelp"]
        self.assertIn("If gSilent Then", code)
        self.assertIn("ShowHelpOf CodeName", code)
        self.assertIn("Application.OnTime Now", code)
        self.assertIn("ShowSheetHelpNow", code)
        self.assertNotIn("Notify", code)
        self.assertIn("ShowHelpOf CodeName", main["ShowSheetHelpNow"])
        self.assertIn("Notify", main["ShowHelpOf"])

    def test_the_press_case_looks_at_help_and_the_three_commands(self) -> None:
        body = self.cases["CasePressFeedback"]
        self.assertIn("        M_Main.PressShape Button", body)
        self.assertLess(
            body.index("            M_Main.PressShape Button"),
            body.index("            M_Main.ReleaseShape"),
        )
        self.assertIn('HELP_BUTTON & "," & COMMAND_BUTTONS', body)

    def test_the_clicked_buttons_are_on_the_sheets_the_template_gives_them(self) -> None:
        for case, sheet, button in (
            ("CaseClickRunButton", "Results", "btn_RunSFT"),
            ("CaseClickValidateButton", "Transactions", "btn_ValidateInputs"),
            ("CaseClickClearButton", "NettingSets", "btn_ClearOutputs"),
        ):
            self.assertIn(f'FindSheet("{sheet}")', self.cases[case], case)
            self.assertIn(f'"{button}"', self.cases[case], case)
            self.assertIn(button, string_constant(self.text, "COMMAND_BUTTONS"))

    def test_the_navigation_case_names_the_shapes_the_bar_draws_and_the_toggle_macro(self) -> None:
        self.assertEqual(
            string_constant(self.text, "NAV_SHAPES").split(","),
            [
                navigation_bar.GROUP_TOP,
                navigation_bar.GROUP_REST,
                navigation_bar.TOGGLE_HIDE,
                navigation_bar.TOGGLE_SHOW,
            ],
        )
        self.assertEqual(string_constant(self.text, "NAV_TOGGLE_HIDE"), navigation_bar.TOGGLE_HIDE)
        self.assertEqual(string_constant(self.text, "NAV_TOGGLE_SHOW"), navigation_bar.TOGGLE_SHOW)
        self.assertEqual(
            "[0]!" + string_constant(self.text, "NAV_TOGGLE_MACRO"), navigation_bar.TOGGLE_MACRO
        )
        main = source(MAIN)
        self.assertRegex(main, r"Public Sub ToggleNavigationBar\(\)")
        self.assertRegex(main, r"Public Function NavigationBarShown\(\)")

    def test_the_navigation_case_clicks_both_triangles_and_the_bar_is_shown_again(self) -> None:
        body = self.cases["CaseNavigationBar"]
        for needed in (
            "ClickButton Sheet, RequireButton(Sheet, NAV_TOGGLE_HIDE",
            "ClickButton Sheet, RequireButton(Sheet, NAV_TOGGLE_SHOW",
            "BarProblems(False)",
            "BarProblems(True)",
        ):
            self.assertIn(needed, body)
        self.assertLess(body.index("BarProblems(False)"), body.index("BarProblems(True)"))
        self.assertIn("M_Main.NavigationBarShown", self.bodies["RestoreWorkbook"])
        self.assertIn("M_Main.ToggleNavigationBar", self.bodies["RestoreWorkbook"])

    def test_the_ribbon_case_checks_the_controls_of_the_ribbon_source(self) -> None:
        go = set(string_constant(self.text, "RIBBON_GO_CONTROLS").split(","))
        self.assertEqual(go, set(ribbon.vba_map("RibbonSheet")))
        commands = string_constant(self.text, "RIBBON_COMMAND_CONTROLS").split(",")
        macros = string_constant(self.text, "RIBBON_COMMAND_MACROS").split(",")
        self.assertEqual(dict(zip(commands, macros, strict=True)), ribbon.vba_map("RibbonMacro"))
        # The macros are those the sheet buttons run, plus the toggle and Help.
        sheet_buttons = {macro for _, macro, _, _ in COMMANDS} | {HELP[1], navigation_bar.TOGGLE_MACRO[4:]} | {
            macro for shapes in BANK_COMMANDS.values() for _, macro, _, _ in shapes}
        self.assertEqual(set(macros), sheet_buttons)
        body = self.cases["CaseRibbon"]
        for needed in ("M_Ribbon.RibbonSheet(", "M_Ribbon.RibbonMacro(", "HasCodeName("):
            self.assertIn(needed, body)


if __name__ == "__main__":
    unittest.main()
