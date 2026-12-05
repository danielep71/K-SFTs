"""Static consistency of the lifecycle suite (tests/modules/TEST_Lifecycle.bas).

The suite runs only in Excel. These tests check, without Excel, what its
source can show: that its expected counts equal the cases and assertions it
contains, that every case runs once, in order, with a well-formed unique
identifier and puts the application state and the inputs back when it fails,
that each case's stated assertion count is right, and that the documented
passing RESULT line matches.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path

from test_vba_harness import CASE_ID, constant, procedures, source

ROOT = Path(__file__).resolve().parents[1]
LIFECYCLE = ROOT / "tests/modules/TEST_Lifecycle.bas"
ASSERT = re.compile(r"TEST_Harness\.Assert\w+ ")


class LifecycleSuiteTest(unittest.TestCase):
    text = source(LIFECYCLE)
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

    def test_a_failing_case_records_its_error_first_then_puts_the_state_back(self) -> None:
        for name, body in self.cases.items():
            handler = body.split("CaseFailed:", 1)[1]
            # RecordCaseError reads the live Err object: nothing, not even On Error Resume Next, comes before it
            self.assertLess(handler.index("RecordCaseError"), handler.index("On Error Resume Next"), name)
            self.assertLess(handler.index("RecordCaseError"), handler.index("RestoreInputs"), name)
            self.assertLess(handler.index("RecordCaseError"), handler.index("RestoreApplication"), name)
        for name in ("CaseValidateRestoresState", "CaseClearRestoresState"):
            self.assertIn("M_Main.gSilent = False", self.cases[name].split("CaseFailed:", 1)[1], name)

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
        self.assertIn(f"cases={cases}; assertions={assertions}; failures=0; cleanup=PASS; recovery=NONE",
                      " ".join(re.sub(r"\n'\s*", " ", self.bodies["RunLifecycleTests"]).split()))

    def test_the_suite_changes_only_the_inputs_it_puts_back(self) -> None:
        for name, body in self.cases.items():
            if "ChangeInput" in body or "RemoveName" in body:
                self.assertIn("RestoreInputs", body.split("CaseFailed:", 1)[0], name)


if __name__ == "__main__":
    unittest.main()
