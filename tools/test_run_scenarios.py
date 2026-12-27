"""Tests of run_scenarios.py: the files, the macro, the comparison, the report and the exit codes,
without LibreOffice."""

from __future__ import annotations

import contextlib
import copy
import io
import json
import re
import shutil
import tempfile
import unittest
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

import fixture_keys
import run_scenarios as rs

ROOT = Path(__file__).resolve().parents[1]
MAPPING = fixture_keys.load_mapping(ROOT)


def case(case_id: str = "XX-01", call: str = "SFT_IssueCount(Array(1))", **expect: Any) -> rs.FunctionCase:
    return rs.FunctionCase(case_id, call, expect or {"number": 1}, "note")


def scenario(**expect: Any) -> rs.Scenario:
    return rs.Scenario("a-scenario", "described", "illustrative-over-collateralised", (),
                       {"line": "OK", **expect})


# A listed code for each severity, for the Checks lines of the fakes: every line names one (#373)
CODE_OF = {"ERROR": "LEG-MV", "WARNING": "BANK-ROW", "INFO": "RUN-CLEAN"}


def coded(row: dict[str, Any]) -> dict[str, Any]:
    """A Checks line with a listed code of its severity and an origin, unless it names its own."""
    return {"Code": CODE_OF.get(str(row.get("Severity")), "RUN-CLEAN"), "Origin": "Fake.Engine", **row}


def run(line: str = "OK | REGULATORY", checks: list[dict[str, Any]] | None = None,
        results: dict[str, dict[str, Any]] | None = None,
        transactions: list[dict[str, Any]] | None = None, fx: list[dict[str, Any]] | None = None) -> rs.ScenarioRun:
    found = rs.ScenarioRun(line, [] if checks is None else [coded(row) for row in checks],
                           {} if results is None else results, [] if transactions is None else transactions)
    found.fx = fx
    return found


class RepositoryFilesTests(unittest.TestCase):
    def test_the_committed_files_load_without_a_problem(self) -> None:
        cases, problems = rs.load_function_cases(ROOT)
        scenarios, more = rs.load_scenarios(ROOT)
        self.assertEqual(problems + more, [])
        self.assertGreater(len(cases), 50)
        self.assertGreater(len(scenarios), 20)

    def test_every_function_is_exercised_and_every_call_names_one(self) -> None:
        cases, _ = rs.load_function_cases(ROOT)
        called = {c.call.split("(")[0] for c in cases}
        self.assertEqual(called, {"SFT_HoldingPeriod", "SFT_ScaledHaircut", "SFT_ExposureSingle",
                                  "SFT_NetExposure", "SFT_GrossExposure", "SFT_IssueCount",
                                  "SFT_ExposureNetted", "SFT_CapitalRequirement"})

    def test_every_scenario_base_is_a_fixture_the_template_can_read(self) -> None:
        scenarios, _ = rs.load_scenarios(ROOT)
        for item in scenarios:
            fixture = json.loads((ROOT / rs.FIXTURES / f"{item.base}.json").read_text(encoding="utf-8"))
            fixture_keys.prototype_inputs(fixture, MAPPING)


class Workspace:
    """A temporary root holding the scenario files, copied from the repository, and their bases."""

    def __init__(self, root: Path) -> None:
        self.root = root
        for relative in (fixture_keys.DOCUMENT, rs.FUNCTIONS, rs.WORKBOOK, rs.LIFECYCLE, rs.PARAMETERS):
            (root / relative).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / relative, root / relative)
        (root / rs.FIXTURES).mkdir(parents=True)
        for path in (ROOT / rs.FIXTURES).glob("*.json"):
            shutil.copy(path, root / rs.FIXTURES / path.name)
        shutil.copytree(ROOT / rs.BANK_FILES, root / rs.BANK_FILES)

    def edit(self, relative: Path, change: Any) -> None:
        path = self.root / relative
        data = json.loads(path.read_text(encoding="utf-8"))
        change(data)
        path.write_text(json.dumps(data), encoding="utf-8")


class LoadProblemTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.ws = Workspace(Path(self._tmp.name))

    def cases_problems(self, change: Any) -> list[str]:
        self.ws.edit(rs.FUNCTIONS, change)
        return rs.load_function_cases(self.ws.root)[1]

    def scenario_problems(self, change: Any) -> list[str]:
        self.ws.edit(rs.WORKBOOK, change)
        return rs.load_scenarios(self.ws.root)[1]

    def test_a_repeated_case_id_is_a_problem(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["cases"].append(copy.deepcopy(data["cases"][0]))
        self.assertTrue(any("repeated" in p for p in self.cases_problems(change)))

    def test_a_call_that_is_not_one_sft_expression_is_a_problem(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["cases"][0]["call"] = "SFT_HoldingPeriod(1): Kill x"
        self.assertTrue(any("one SFT_* expression" in p for p in self.cases_problems(change)))

    def test_an_unknown_error_or_a_missing_expectation_is_a_problem(self) -> None:
        def unknown(data: dict[str, Any]) -> None:
            data["cases"][0]["expect"] = {"error": "#BOOM!"}

        def both(data: dict[str, Any]) -> None:
            data["cases"][0]["expect"] = {"error": "#NUM!", "number": 1}
        self.assertTrue(any("unknown worksheet error" in p for p in self.cases_problems(unknown)))
        self.assertTrue(any("exactly one" in p for p in self.cases_problems(both)))

    def test_a_non_finite_expected_number_is_a_problem(self) -> None:
        self.ws.edit(rs.FUNCTIONS, lambda data: data["cases"][0].update(expect={"number": 1}))
        path = self.ws.root / rs.FUNCTIONS
        path.write_text(path.read_text(encoding="utf-8").replace('"number": 1', '"number": 1e999', 1),
                        encoding="utf-8")
        self.assertTrue(any("not finite" in p for p in rs.load_function_cases(self.ws.root)[1]))

    def test_a_check_names_a_listed_code_of_its_severity(self) -> None:
        def unlisted(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["checks"] = [{"severity": "ERROR", "code": "LEG-NOPE"}]

        def other_severity(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["checks"] = [{"severity": "WARNING", "code": "LEG-MV"}]

        def bare(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["checks"] = [{"severity": "ERROR"}]

        def code_alone(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["checks"] = [{"severity": "ERROR", "code": "LEG-MV", "field": "Market value"}]
        self.assertTrue(any("code 'LEG-NOPE' is not listed as ERROR" in p for p in self.scenario_problems(unlisted)))
        self.assertTrue(any("code 'LEG-MV' is not listed as WARNING" in p
                            for p in self.scenario_problems(other_severity)))
        self.assertTrue(any("a check needs a severity and a text or a code" in p for p in self.scenario_problems(bare)))
        self.assertFalse(any("check" in p for p in self.scenario_problems(code_alone)))

    def test_an_unknown_operation_is_a_problem_and_validate_is_kept(self) -> None:
        def unknown(data: dict[str, Any]) -> None:
            data["scenarios"][0]["operation"] = "explode"
        self.assertTrue(any("operation must be one of run, validate, clear, none" in p
                            for p in self.scenario_problems(unknown)))
        self.ws.edit(rs.WORKBOOK, lambda data: data["scenarios"][0].update(operation="validate"))
        scenarios, problems = rs.load_scenarios(self.ws.root)
        self.assertEqual(problems, [])
        committed = rs.load_scenarios(ROOT)[0]
        self.assertEqual([s.operation for s in scenarios], ["validate"] + [s.operation for s in committed[1:]])
        self.assertEqual(committed[0].operation, "run")  # the default, without the key

    def test_an_insert_rows_step_needs_its_table_row_and_count(self) -> None:
        def insert(data: dict[str, Any]) -> None:
            data["scenarios"][0]["steps"] = [{"op": "insert_rows", "table": "HC_Table", "row": 0}]
        self.assertTrue(any("step insert_rows lacks 'count'" in p for p in self.scenario_problems(insert)))

    def test_a_results_status_or_a_press_step_outside_their_lists_is_a_problem(self) -> None:
        def status(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["results_status"] = "STALE"

        def press(data: dict[str, Any]) -> None:
            data["scenarios"][0]["steps"] = [{"op": "press", "button": "explode"}, {"op": "press"}]
        self.assertTrue(any("results_status must be one of" in p for p in self.scenario_problems(status)))
        found = self.scenario_problems(press)
        self.assertTrue(any("step press names 'explode'" in p for p in found))
        self.assertTrue(any("step press lacks 'button'" in p for p in found))

    def test_text_ids_must_name_an_output_sheet_and_lists(self) -> None:
        def bad(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["text_ids"] = {"Params": {"Code": ["x"]}, "Results": {"NettingSetID": []}}
        self.assertEqual(len([p for p in self.scenario_problems(bad) if "text_ids names" in p]), 2)

    def test_run_item_passes_the_operation_to_the_engine(self) -> None:
        seen: list[str] = []

        class Recorder:
            def run_scenario(self, inputs: Any, mapping: Any, steps: Any, operation: str = "run") -> rs.ScenarioRun:
                seen.append(operation)
                return rs.ScenarioRun("OK")
        mapping = fixture_keys.load_mapping(ROOT)
        base = rs.load_scenarios(ROOT)[0][0].base
        for operation in ("validate", "run"):
            rs.run_item(ROOT, Recorder(), mapping, base, (), rs.Outcome("x", "scenario"),  # type: ignore[arg-type]
                        lambda run: [], operation)
        self.assertEqual(seen, ["validate", "run"])

    def test_a_scenario_with_a_missing_base_or_a_bad_step_is_a_problem(self) -> None:
        def base(data: dict[str, Any]) -> None:
            data["scenarios"][0]["base"] = "illustrative-no-such-case"

        def step(data: dict[str, Any]) -> None:
            data["scenarios"][1]["steps"] = [{"op": "explode"}, {"op": "set", "table": "T"}]
        self.assertTrue(any("does not exist" in p for p in self.scenario_problems(base)))
        found = self.scenario_problems(step)
        self.assertTrue(any("unknown step" in p for p in found))
        self.assertTrue(any("lacks" in p for p in found))

    def test_a_bank_step_needs_a_bank_sheet_and_a_file_of_tests_bankfiles(self) -> None:
        def missing(data: dict[str, Any]) -> None:
            data["scenarios"][0]["steps"] = [{"op": "load_bank", "sheet": "BankNettingSets", "file": "no-such.csv"}]

        def sheet(data: dict[str, Any]) -> None:
            data["scenarios"][0]["steps"] = [{"op": "clear_bank", "sheet": "Results"}]
        self.assertTrue(any("is not in tests/bankfiles" in p for p in self.scenario_problems(missing)))
        self.assertTrue(any("not a bank sheet" in p for p in self.scenario_problems(sheet)))

    def test_a_check_without_a_severity_is_a_problem(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["checks"] = [{"contains": "x"}]
        self.assertTrue(any("severity and a text" in p for p in self.scenario_problems(change)))

    def test_a_print_header_that_is_not_a_regular_expression_is_a_problem(self) -> None:
        def change(data: dict[str, Any]) -> None:
            data["scenarios"][0]["expect"]["print_header"] = "Run ("
        self.assertTrue(any("print_header must be a regular expression" in p for p in self.scenario_problems(change)))

    def test_the_wrong_kind_is_refused(self) -> None:
        self.ws.edit(rs.FUNCTIONS, lambda data: data.update(kind="sft-expected"))
        with self.assertRaises(ValueError):
            rs.load_function_cases(self.ws.root)


class LifecycleTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.ws = Workspace(Path(self._tmp.name))

    def problems(self, change: Any) -> list[str]:
        shutil.copy(ROOT / rs.LIFECYCLE, self.ws.root / rs.LIFECYCLE)  # each change starts from the real file
        self.ws.edit(rs.LIFECYCLE, change)
        return rs.load_lifecycles(self.ws.root)[1]

    def test_the_committed_file_loads_without_a_problem(self) -> None:
        found, problems = rs.load_lifecycles(ROOT)
        self.assertEqual(problems, [])
        self.assertGreaterEqual(len(found), 5)
        self.assertTrue(all(len(life.phases) >= 2 for life in found))

    def test_a_lifecycle_needs_two_phases_a_known_base_and_a_phase_that_comes_before(self) -> None:
        def short(data: dict[str, Any]) -> None:
            data["scenarios"][0]["phases"] = data["scenarios"][0]["phases"][:1]

        def base(data: dict[str, Any]) -> None:
            data["scenarios"][0]["base"] = "illustrative-no-such-case"

        def forward(data: dict[str, Any]) -> None:
            data["scenarios"][0]["phases"][1]["same_as"] = 2

        def line(data: dict[str, Any]) -> None:
            del data["scenarios"][0]["phases"][0]["expect"]["line"]
        self.assertTrue(any("at least two" in p for p in self.problems(short)))
        self.assertTrue(any("does not exist" in p for p in self.problems(base)))
        self.assertTrue(any("does not come before" in p for p in self.problems(forward)))
        self.assertTrue(any("must expect a line" in p for p in self.problems(line)))

    def test_a_step_is_checked_like_those_of_a_scenario(self) -> None:
        def step(data: dict[str, Any]) -> None:
            data["scenarios"][0]["phases"][0]["steps"] = [{"op": "explode"}]
        self.assertTrue(any("unknown step" in p for p in self.problems(step)))


def lifecycle(**phase2: Any) -> rs.Lifecycle:
    first = rs.Phase((), {"line": "OK"}, None, False)
    second = rs.Phase((), {"line": "OK"}, phase2.get("same_as"), phase2.get("matches_fresh", False))
    return rs.Lifecycle("a-lifecycle", "described", "illustrative-over-collateralised", (first, second))


def tables(status: str = "VALID", rows: int = 1) -> rs.ScenarioRun:
    return rs.ScenarioRun("OK", [], {"A": {"Status": status}}, [], [{"n": i} for i in range(rows)],
                          [{"leg": i} for i in range(rows)])


def drift(found: list[str]) -> list[str]:
    """The findings about one run differing from another, not those about a run's own content."""
    return [f for f in found if "differs" in f or "keeps what" in f]


class EvaluateLifecycleTests(unittest.TestCase):
    def test_equal_tables_pass_and_a_difference_in_each_table_is_found(self) -> None:
        run_ = tables()
        self.assertEqual(drift(rs.evaluate_lifecycle(lifecycle(same_as=1), [run_, tables()], {})), [])
        for name in ("Results", "Positions", "LegCalc", "Checks"):
            other = tables()
            assert other.results is not None and other.positions is not None
            assert other.legcalc is not None and other.checks is not None
            if name == "Results":
                other.results["A"] = {"Status": "X"}
            elif name == "Positions":
                other.positions.append({"n": 9})
            elif name == "LegCalc":
                other.legcalc.append({"leg": 9})
            else:
                other.checks.append({"Severity": "ERROR"})
            found = rs.evaluate_lifecycle(lifecycle(same_as=1), [run_, other], {})
            self.assertTrue(any(name in f for f in found), name)

    def test_a_phase_that_must_match_a_fresh_run_fails_when_it_keeps_residue(self) -> None:
        fresh = {2: tables(rows=1)}
        found = rs.evaluate_lifecycle(lifecycle(matches_fresh=True), [tables(), tables(rows=3)], fresh)
        self.assertTrue(any("keeps what an earlier run left" in f and "Positions" in f for f in found))
        self.assertEqual(drift(rs.evaluate_lifecycle(lifecycle(matches_fresh=True), [tables(), tables()], fresh)), [])

    def test_each_phase_is_judged_by_its_own_expectation(self) -> None:
        first = rs.Phase((), {"line": "OK", "statuses": {"A": "VALID"}}, None, False)
        second = rs.Phase((), {"line": "OK", "statuses": {"A": "INVALID"}}, None, False)
        life = rs.Lifecycle("x", "d", "illustrative-over-collateralised", (first, second))
        found = rs.evaluate_lifecycle(life, [tables(), tables()], {})
        self.assertTrue(any(f.startswith("phase 2: A: status") for f in found))
        self.assertFalse(any(f.startswith("phase 1: A: status") for f in found))


class MacroTests(unittest.TestCase):
    def test_each_case_is_trapped_and_named(self) -> None:
        text = rs.function_macro([case("AA-01", "SFT_HoldingPeriod(1)"),
                                  case("AA-02", "SFT_IssueCount(Array())", error="#NUM!")])
        self.assertIn("v = SFT_HoldingPeriod(1)", text)
        self.assertIn("v = SFT_IssueCount(Array())", text)
        self.assertEqual(text.count("On Error Resume Next"), 2)
        self.assertEqual(text.count("On Error GoTo 0"), 2)
        self.assertIn('"AA-02=ERROR "', text)
        self.assertTrue(text.rstrip().endswith("End Function"))

    def test_the_output_is_read_back_by_id(self) -> None:
        found = rs.parse_function_output("AA-01=NUMBER 5;AA-02=ERROR 2036;AA-03=RAISED 9;AA-04=OTHER ;")
        self.assertEqual(found["AA-01"], ("NUMBER", "5"))
        self.assertEqual(found["AA-02"], ("ERROR", "2036"))
        self.assertEqual(found["AA-03"], ("RAISED", "9"))
        self.assertEqual(found["AA-04"], ("OTHER", ""))


class EvaluateFunctionTests(unittest.TestCase):
    def test_a_number_inside_and_outside_the_bound(self) -> None:
        wanted = case(number=1e6)
        self.assertTrue(rs.evaluate_function(wanted, ("NUMBER", "1000000.0005")).passed)  # bound 1e-3
        self.assertFalse(rs.evaluate_function(wanted, ("NUMBER", "1000000.002")).passed)
        self.assertTrue(rs.evaluate_function(case(number=0.0), ("NUMBER", "5e-10")).passed)
        self.assertFalse(rs.evaluate_function(case(number=0.0), ("NUMBER", "2e-9")).passed)

    def test_the_expected_error_must_be_that_error(self) -> None:
        wanted = case(error="#NUM!")
        self.assertTrue(rs.evaluate_function(wanted, ("ERROR", "2036")).passed)
        self.assertFalse(rs.evaluate_function(wanted, ("ERROR", "2015")).passed)
        self.assertFalse(rs.evaluate_function(wanted, ("NUMBER", "0")).passed)

    def test_a_number_where_an_error_is_expected_and_the_reverse_fail(self) -> None:
        self.assertFalse(rs.evaluate_function(case(number=1), ("ERROR", "2036")).passed)
        self.assertFalse(rs.evaluate_function(case(number=1), ("OTHER", "")).passed)

    def test_a_call_that_raises_fails_whatever_it_expected(self) -> None:
        self.assertFalse(rs.evaluate_function(case(error="#NUM!"), ("RAISED", "9")).passed)
        self.assertFalse(rs.evaluate_function(case(number=1), ("RAISED", "6")).passed)

    def test_a_case_that_did_not_run_fails(self) -> None:
        self.assertFalse(rs.evaluate_function(case(), None).passed)

    def test_infinity_and_text_are_not_numbers(self) -> None:
        self.assertFalse(rs.evaluate_function(case(number=1), ("NUMBER", "inf")).passed)
        self.assertFalse(rs.evaluate_function(case(number=1), ("NUMBER", "abc")).passed)


class EvaluateScenarioTests(unittest.TestCase):
    ERROR_ROW = {"Severity": "ERROR", "Sheet": "Transactions", "Message": "Market value must be a number"}

    def test_the_line_is_compared_by_its_first_word(self) -> None:
        self.assertTrue(rs.evaluate_scenario(scenario(), run("OK | x | y")).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(), run("STOPPED |  | errors 1")).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(line=""), run("")).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(line=""), run("OK")).passed)

    def test_a_status_must_be_that_status(self) -> None:
        results = {"NS": {"Status": "VALID"}}
        self.assertTrue(rs.evaluate_scenario(scenario(statuses={"NS": "VALID"}), run(results=results)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(statuses={"NS": "INVALID"}), run(results=results)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(statuses={"OTHER": "VALID"}), run(results=results)).passed)

    def test_an_exposure_is_compared_to_a_relative_1e_9(self) -> None:
        results = {"NS": {"Status": "VALID", "E* (EAD)": 1000.0}}
        self.assertTrue(rs.evaluate_scenario(scenario(exposures={"NS": 1000.0000001}), run(results=results)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(exposures={"NS": 1000.01}), run(results=results)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(exposures={"OTHER": 1000.0}), run(results=results)).passed)

    def test_the_print_header_must_match_whole_and_an_unread_header_fails(self) -> None:
        expect = scenario(print_header=r"Reporting date 2026-09-30 \| REGULATORY \| Run \d{4}-\d{2}-\d{2}")
        header = "Reporting date 2026-09-30 | REGULATORY | Run 2026-12-17"
        self.assertTrue(rs.evaluate_scenario(expect, rs.ScenarioRun("OK", print_header=header)).passed)
        self.assertFalse(rs.evaluate_scenario(expect, rs.ScenarioRun("OK", print_header=header + " x")).passed)
        self.assertFalse(rs.evaluate_scenario(expect, rs.ScenarioRun(
            "OK", print_header=header.replace("REGULATORY", "WHAT-IF"))).passed)
        self.assertFalse(rs.evaluate_scenario(expect, rs.ScenarioRun("OK")).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(), rs.ScenarioRun("OK")).passed)

    def test_the_shading_must_match_the_errors_of_checks_both_ways(self) -> None:
        side = {"Severity": "ERROR", "Sheet": "Transactions", "Row": 6.0,
                "Message": "Side must be LENT or RECEIVED - transaction T1 rejected."}
        shaded = run(checks=[side])
        shaded.shaded = [("tx-side", 6)]
        self.assertTrue(rs.evaluate_scenario(scenario(), shaded).passed)
        unshaded = run(checks=[side])
        self.assertIn("Transactions!I6 is not shaded by tx-side", rs.evaluate_scenario(scenario(), unshaded).failures[0])
        extra = run()
        extra.shaded = [("tx-side", 7)]
        self.assertIn("Transactions!I7 is shaded by tx-side", rs.evaluate_scenario(scenario(), extra).failures[0])
        stopped = run("STOPPED | x")  # the engine may not have read the legs: a shaded cell is not a failure
        stopped.shaded = [("tx-side", 7)]
        self.assertTrue(rs.evaluate_scenario(scenario(line="STOPPED"), stopped).passed)

    def test_a_repeated_netting_set_is_shaded_on_rows_the_engine_does_not_report(self) -> None:
        first = {"Severity": "ERROR", "Sheet": "NettingSets", "Row": 7,
                 "Message": "Netting-set ID also entered on row 8 - exposure withheld."}
        found = run(checks=[first])
        found.shaded = [("ns-duplicate", 7), ("ns-duplicate", 8)]
        self.assertTrue(rs.evaluate_scenario(scenario(), found).passed)

    def test_an_exempt_cell_is_left_out_of_the_comparison_both_ways(self) -> None:
        value = {"Severity": "ERROR", "Sheet": "Transactions", "Row": 5,
                 "Message": "Market value must be a number above 0 - transaction T1 rejected."}
        exempt = scenario(shading_exempt=[{"rule": "tx-market-value", "row": 5, "reason": "x"}])
        self.assertTrue(rs.evaluate_scenario(exempt, run(checks=[value])).passed)
        shaded = run(checks=[value])
        shaded.shaded = [("tx-market-value", 5)]
        self.assertTrue(rs.evaluate_scenario(exempt, shaded).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(), run(checks=[value])).passed)

    def test_the_cells_a_case_lists_must_be_exactly_those_shaded(self) -> None:
        found = run(checks=[{"Severity": "ERROR", "Sheet": "Transactions", "Row": 5, "Message": "Leg ID entered twice"}])
        found.shaded = [("tx-duplicate", 5)]
        self.assertTrue(rs.evaluate_scenario(scenario(shaded=[{"rule": "tx-duplicate", "row": 5}]), found).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(shaded=[]), found).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(shaded=[{"rule": "tx-duplicate", "row": 6}]), found).passed)

    def test_an_unread_shading_fails_a_completed_run_only(self) -> None:
        unread = run()
        unread.shaded = None
        self.assertIn("could not be evaluated", rs.evaluate_scenario(scenario(), unread).failures[0])
        stopped = run("STOPPED | x")
        stopped.shaded = None
        self.assertTrue(rs.evaluate_scenario(scenario(line="STOPPED"), stopped).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(line="STOPPED", shaded=[]), stopped).passed)

    def test_a_shaded_cell_must_name_a_rule_and_a_row(self) -> None:
        folder = Path(tempfile.mkdtemp(prefix="scenarios-"))
        try:
            shutil.copytree(ROOT / "tests", folder / "tests")
            path = folder / rs.WORKBOOK
            data = json.loads(path.read_text(encoding="utf-8"))
            data["scenarios"][0]["expect"]["shaded"] = [{"rule": "no-such-rule", "row": 5}, {"rule": "tx-side"}]
            data["scenarios"][0]["expect"]["shading_exempt"] = [{"rule": "tx-side", "row": 5}]
            path.write_text(json.dumps(data), encoding="utf-8")
            problems = rs.load_scenarios(folder)[1]
        finally:
            shutil.rmtree(folder)
        self.assertEqual(len([p for p in problems if "a shaded cell needs a rule" in p]), 2)
        self.assertEqual(len([p for p in problems if "exempt from the shading check needs" in p]), 1)

    def test_an_id_read_back_as_a_number_fails_text_ids(self) -> None:
        want = scenario(text_ids={"Results": {"NettingSetID": ["00123"]}, "Positions": {"Position": ["123456"]}})
        good = rs.ScenarioRun("OK", [], {"00123": {"NettingSetID": "00123"}}, [], [{"Position": "123456"}])
        self.assertTrue(rs.evaluate_scenario(want, good).passed)
        number = rs.ScenarioRun("OK", [], {"123.0": {"NettingSetID": 123.0}}, [], [{"Position": 123456.0}])
        failures = rs.evaluate_scenario(want, number).failures
        self.assertEqual(len([f for f in failures if "is not text" in f]), 2)
        self.assertIn("LegCalc could not be read; its IDs cannot be checked",
                      rs.evaluate_scenario(scenario(text_ids={"LegCalc": {"LegID": ["1"]}}), good).failures)

    def test_the_fx_source_is_read_from_the_result_line(self) -> None:
        line = "OK | REGULATORY | errors 0 | warnings 0 | FX ECB reference rate of 2026-09-30 | CRR: E* 1"
        self.assertTrue(rs.evaluate_scenario(scenario(fx_source="ECB reference rate of 2026-09-30"),
                                             rs.ScenarioRun(line)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_source="Manual"), rs.ScenarioRun(line)).passed)

    def test_an_fx_rate_is_compared_to_a_relative_1e_9_and_an_unread_table_fails(self) -> None:
        table = [{"Currency Code": "EUR", rs.FX_RATE_HEADER: 1.0}, {"Currency Code": "USD", rs.FX_RATE_HEADER: 1.17}]
        self.assertTrue(rs.evaluate_scenario(scenario(fx_rates={"USD": 1.1700000001}), run(fx=table)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_rates={"USD": 1.18}), run(fx=table)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_rates={"GBP": 1.0}), run(fx=table)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_rates={"USD": 1.17}), rs.ScenarioRun("OK")).passed)

    def test_an_fx_rate_formula_is_compared_as_entered(self) -> None:
        table = [{"Currency Code": "USD", rs.FX_RATE_HEADER: 1.1355, rs.FX_RATE_FORMULA: "=1.1+0.0355"}]
        self.assertTrue(rs.evaluate_scenario(scenario(fx_formulas={"USD": "=1.1+0.0355"}), run(fx=table)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_formulas={"USD": "1.1355"}), run(fx=table)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(fx_formulas={"USD": "=1"}), rs.ScenarioRun("OK")).passed)

    def test_a_download_step_names_a_known_fault(self) -> None:
        self.assertEqual(rs.check_step("s", {"op": "download_prices", "ecb_answer": ["CURRENCY"]}), [])
        self.assertEqual(rs.check_step("s", {"op": "download_prices", "fault": "ecb-offline"}), [])
        self.assertEqual(rs.check_step("s", {"op": "download_prices"}), [])
        self.assertTrue(rs.check_step("s", {"op": "download_prices", "fault": "network-down"}))

    def test_a_listed_check_needs_severity_text_and_sheet(self) -> None:
        want = {"severity": "ERROR", "contains": "must be a number", "sheet": "Transactions"}
        self.assertTrue(rs.evaluate_scenario(scenario(checks=[want]), run(checks=[self.ERROR_ROW])).passed)
        for change in ({"severity": "WARNING"}, {"contains": "other"}, {"sheet": "Params"}):
            self.assertFalse(rs.evaluate_scenario(scenario(checks=[{**want, **change}]),
                                                  run(checks=[self.ERROR_ROW])).passed)

    def test_a_listed_check_may_give_the_code_and_the_field(self) -> None:
        line = {**self.ERROR_ROW, "Code": "LEG-MV", "Field": "Market value"}
        want = {"severity": "ERROR", "code": "LEG-MV", "field": "Market value"}
        self.assertTrue(rs.evaluate_scenario(scenario(checks=[want]), run(checks=[line])).passed)
        for change in ({"code": "LEG-CCY"}, {"field": "Currency"}):
            failures = rs.evaluate_scenario(scenario(checks=[{**want, **change}]), run(checks=[line])).failures
            self.assertTrue(any(f.startswith("Checks lacks ERROR code") for f in failures), failures)
        absent = rs.evaluate_scenario(scenario(checks_absent=[want]), run(checks=[line])).failures
        self.assertIn("Checks holds ERROR code 'LEG-MV' field 'Market value'", absent)

    def test_every_line_of_checks_names_a_listed_code_of_its_severity_and_an_origin(self) -> None:
        for line, text in (({"Code": "LEG-NOPE"}, "has code 'LEG-NOPE', not one of docs/CHECK_CODES.md"),
                           ({"Code": None}, "has code None"),
                           ({"Code": "TX-MATURED"}, "has code TX-MATURED, listed as WARNING"),
                           ({"Origin": ""}, "names no origin")):
            with self.subTest(line=line):
                failures = rs.evaluate_scenario(scenario(), run(checks=[{**self.ERROR_ROW, **line}])).failures
                self.assertTrue(any(f.startswith("Checks line 1 (ERROR 'Market value must be a number')") and
                                    text in f for f in failures), failures)
        done = run()
        done.loads = [{"line": "LOADED | x", "checks": [{"Severity": "INFO", "Message": "Loaded", "Origin": "M.P"}]}]
        failures = rs.evaluate_scenario(scenario(loads=[{"line": "LOADED"}]), done).failures
        self.assertTrue(any(f.startswith("bank step 1: Checks line 1") for f in failures), failures)

    def test_an_unreadable_checks_table_satisfies_no_listed_check(self) -> None:
        want = {"severity": "ERROR", "contains": "x"}
        self.assertFalse(rs.evaluate_scenario(scenario(checks=[want]), rs.ScenarioRun("OK")).passed)

    def test_an_absence_is_not_shown_on_a_table_that_could_not_be_read(self) -> None:
        unreadable = rs.ScenarioRun("OK")
        bad = {"severity": "ERROR", "contains": "x"}
        self.assertFalse(rs.evaluate_scenario(scenario(checks_absent=[bad]), unreadable).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(results_empty=True), unreadable).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(transaction_rows={"NS": 0}), unreadable).passed)
        # a readable, empty table does show it
        self.assertTrue(rs.evaluate_scenario(scenario(checks_absent=[bad]), run()).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(transaction_rows={"NS": 0}), run()).passed)

    def test_a_forbidden_check_must_be_absent(self) -> None:
        bad = {"severity": "ERROR", "contains": "must be a number"}
        self.assertFalse(rs.evaluate_scenario(scenario(checks_absent=[bad]), run(checks=[self.ERROR_ROW])).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(checks_absent=[bad]), run()).passed)

    def test_the_results_status_is_read_by_its_first_words_and_an_unread_line_fails(self) -> None:
        current = rs.ScenarioRun("OK", results_status="Results current: the inputs are as the run read them.")
        stale = rs.ScenarioRun("OK", results_status="OUT OF DATE: an input changed; press Run SFT.")
        blank = rs.ScenarioRun("OK", results_status="")
        for state, shown in (("CURRENT", current), ("OUT OF DATE", stale), ("NONE", blank)):
            self.assertTrue(rs.evaluate_scenario(scenario(results_status=state), shown).passed, state)
            for other in [run for run in (current, stale, blank) if run is not shown]:
                self.assertFalse(rs.evaluate_scenario(scenario(results_status=state), other).passed, state)
            self.assertFalse(rs.evaluate_scenario(scenario(results_status=state), rs.ScenarioRun("OK")).passed)
        odd = rs.ScenarioRun("OK", results_status="Err:539")
        self.assertFalse(rs.evaluate_scenario(scenario(results_status="NONE"), odd).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(), rs.ScenarioRun("OK")).passed)  # not asked, not read

    def test_results_empty_and_checks_unreadable(self) -> None:
        self.assertTrue(rs.evaluate_scenario(scenario(results_empty=True), run()).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(results_empty=True),
                                              run(results={"NS": {"Status": "VALID"}})).passed)
        self.assertTrue(rs.evaluate_scenario(scenario(checks_unreadable=True), rs.ScenarioRun("OK")).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(checks_unreadable=True), run()).passed)

    def test_each_bank_step_is_compared_by_the_start_of_its_line_and_the_checks_after_it(self) -> None:
        want = [{"line": "LOADED | 2 read", "checks": [{"severity": "WARNING", "contains": "line 3"}]}]
        warning = {"Severity": "WARNING", "Sheet": "BankNettingSets", "Message": "Row not loaded (line 3)"}
        done = run()
        done.loads = [{"line": "LOADED | 2 read | 1 loaded | 1 rejected | text", "checks": [coded(warning)]}]
        self.assertTrue(rs.evaluate_scenario(scenario(loads=want), done).passed)
        done.loads[0]["checks"] = []
        self.assertFalse(rs.evaluate_scenario(scenario(loads=want), done).passed)
        done.loads = [{"line": "REFUSED | x", "checks": [coded(warning)]}]
        self.assertFalse(rs.evaluate_scenario(scenario(loads=want), done).passed)
        done.loads = []  # a step that never ran
        self.assertFalse(rs.evaluate_scenario(scenario(loads=want), done).passed)

    def test_a_bank_sheet_holds_exactly_the_rows_listed_with_their_values(self) -> None:
        want = {"netting": [{"NettingSetID": "NS", "Sum E (lent)": 1.5}]}
        done = run()
        row: dict[str, Any] = {"NettingSetID": "NS", "Sum E (lent)": 1.5, "Comment": ""}
        done.bank = {"netting": [row]}
        self.assertTrue(rs.evaluate_scenario(scenario(bank=want), done).passed)
        row["Sum E (lent)"] = 15.0
        self.assertFalse(rs.evaluate_scenario(scenario(bank=want), done).passed)
        done.bank["netting"] = [{"NettingSetID": "NS", "Sum E (lent)": 1.5}, {"NettingSetID": "MORE"}]
        self.assertFalse(rs.evaluate_scenario(scenario(bank=want), done).passed)
        done.bank["netting"] = None
        self.assertFalse(rs.evaluate_scenario(scenario(bank=want), done).passed)

    def test_a_long_bank_sheet_is_checked_by_its_count_and_the_rows_named(self) -> None:
        want = {"netting": {"count": 3, "3": {"NettingSetID": "00123"}}}
        done = run()
        rows: list[dict[str, Any]] = [{"NettingSetID": "A"}, {"NettingSetID": "B"}, {"NettingSetID": "00123"}]
        done.bank = {"netting": rows}
        self.assertTrue(rs.evaluate_scenario(scenario(bank=want), done).passed)
        rows[2]["NettingSetID"] = 123.0
        self.assertFalse(rs.evaluate_scenario(scenario(bank=want), done).passed)
        done.bank["netting"] = rows[:2]
        self.assertFalse(rs.evaluate_scenario(scenario(bank=want), done).passed)

    def test_transaction_rows_are_counted_per_netting_set(self) -> None:
        rows = [{"NettingSetID": "A"}, {"NettingSetID": "A"}, {"NettingSetID": "B"}]
        self.assertTrue(rs.evaluate_scenario(scenario(transaction_rows={"A": 2, "C": 0}),
                                             run(transactions=rows)).passed)
        self.assertFalse(rs.evaluate_scenario(scenario(transaction_rows={"A": 0}), run(transactions=rows)).passed)


RATIO = 0.08


def netted_run() -> rs.ScenarioRun:
    """One VALID netting set under a netting agreement, built so that every sum reconciles."""
    row: dict[str, Any] = {"NettingSetID": "A", "MNA": "Y", "Status": "VALID", "Sum E (lent)": 100.0,
           "Sum C (received)": 90.0, "Net exposure": 2.0, "Gross exposure": 6.0, "N (issues)": 4.0,
           "0.4 x net": 0.8, "0.6 x gross / sqrt(N)": 1.8, "FX term": 0.5,
           "E* (EAD)": 100.0 - 90.0 + 0.8 + 1.8 + 0.5, "Risk weight (illustrative)": 0.5}
    row["RWA (illustrative)"] = row["E* (EAD)"] * 0.5
    row["Own funds requirement (illustrative)"] = row["RWA (illustrative)"] * RATIO
    total = {"NettingSetID": "TOTAL CRR", "E* (EAD)": row["E* (EAD)"], "RWA (illustrative)": row["RWA (illustrative)"],
             "Own funds requirement (illustrative)": row["Own funds requirement (illustrative)"],
             "Status": "1 of 1 netting set(s) VALID; 0 withheld"}
    positions = [
        {"NettingSetID": "A", "Kind": "CURRENCY", "Lent / posted (E)": 100.0, "Received / held (C)": 60.0, "FX term": 0.5},
        {"NettingSetID": "A", "Kind": "CURRENCY", "Lent / posted (E)": 0.0, "Received / held (C)": 30.0},
        {"NettingSetID": "A", "Kind": "ISSUE", "E_s x H_s": 5.0, "|E_s| x H_s": 5.0, "Counted in N / currency role": "Y"},
        {"NettingSetID": "A", "Kind": "ISSUE", "E_s x H_s": -3.0, "|E_s| x H_s": 1.0, "Counted in N / currency role": "Y"},
        {"NettingSetID": "A", "Kind": "ISSUE", "E_s x H_s": 0.0, "|E_s| x H_s": 0.0, "Counted in N / currency role": "Y"},
        {"NettingSetID": "A", "Kind": "ISSUE", "E_s x H_s": 0.0, "|E_s| x H_s": 0.0, "Counted in N / currency role": "Y"}]
    return rs.ScenarioRun("OK", [], {"A": row, "TOTAL CRR": total}, [], positions)


def single_run() -> rs.ScenarioRun:
    row = {"NettingSetID": "B", "MNA": "N", "Status": "VALID", "Sum E (lent)": 30.0, "Sum C (received)": 36.0,
           "FX term": 1.0, "E* (EAD)": 1.0, "Risk weight (illustrative)": 1.0, "RWA (illustrative)": 1.0,
           "Own funds requirement (illustrative)": RATIO}
    total = {"NettingSetID": "TOTAL CRR", "E* (EAD)": 1.0, "RWA (illustrative)": 1.0,
             "Own funds requirement (illustrative)": RATIO, "Status": "1 of 1 netting set(s) VALID; 0 withheld"}
    positions = [
        {"NettingSetID": "B", "Kind": "TRANSACTION", "Position": "T1", "Lent / posted (E)": 10.0,
         "Received / held (C)": 16.0, "FX term": 0.0, "E x (1 + H)": 10.0, "C x (1 - H - Hfx)": 11.0,
         "E* (transaction)": 0.0},
        {"NettingSetID": "B", "Kind": "TRANSACTION", "Position": "T2", "Lent / posted (E)": 20.0,
         "Received / held (C)": 20.0, "FX term": 1.0, "E x (1 + H)": 20.0, "C x (1 - H - Hfx)": 19.0,
         "E* (transaction)": 1.0}]
    return rs.ScenarioRun("OK", [], {"B": row, "TOTAL CRR": total}, [], positions)


def withheld_run() -> rs.ScenarioRun:
    row = {"NettingSetID": "W", "MNA": "Y", "Status": "INCOMPLETE: 1 of 2 transaction(s) rejected"}
    total = {"NettingSetID": "TOTAL CRR", "E* (EAD)": 0.0, "RWA (illustrative)": 0.0,
             "Own funds requirement (illustrative)": 0.0, "Status": "0 of 1 netting set(s) VALID; 1 withheld"}
    return rs.ScenarioRun("OK", [], {"W": row, "TOTAL CRR": total}, [], [])


class ReconcileTests(unittest.TestCase):
    def test_a_run_whose_outputs_agree_reconciles(self) -> None:
        for run_ in (netted_run(), single_run(), withheld_run()):
            self.assertEqual(rs.reconcile(run_, RATIO), [])

    def test_a_stopped_run_with_nothing_written_reconciles_and_leftover_rows_do_not(self) -> None:
        self.assertEqual(rs.reconcile(rs.ScenarioRun("STOPPED", [], {}, [], []), RATIO), [])
        left = rs.ScenarioRun("STOPPED", [], {}, [], [{"NettingSetID": "X", "Kind": "ISSUE"}])
        self.assertTrue(rs.reconcile(left, RATIO))

    def test_an_unreadable_table_does_not_reconcile(self) -> None:
        self.assertTrue(rs.reconcile(rs.ScenarioRun("OK"), RATIO))

    def test_each_netted_figure_is_tied_to_its_positions(self) -> None:
        for key in ("Sum E (lent)", "Sum C (received)", "Net exposure", "Gross exposure", "N (issues)",
                    "0.4 x net", "0.6 x gross / sqrt(N)", "FX term", "E* (EAD)"):
            run_ = netted_run()
            assert run_.results is not None
            run_.results["A"][key] = run_.results["A"][key] + 1.0
            self.assertTrue(rs.reconcile(run_, RATIO), key)

    def test_each_single_figure_is_tied_to_its_transactions(self) -> None:
        for key in ("Sum E (lent)", "Sum C (received)", "FX term", "E* (EAD)"):
            run_ = single_run()
            assert run_.results is not None
            run_.results["B"][key] = run_.results["B"][key] + 1.0
            self.assertTrue(rs.reconcile(run_, RATIO), key)
        run_ = single_run()
        assert run_.positions is not None
        run_.positions[1]["E* (transaction)"] = 2.0
        self.assertTrue(any("its terms give" in f for f in rs.reconcile(run_, RATIO)))

    def test_the_own_funds_chain_and_the_sign_are_checked(self) -> None:
        run_ = netted_run()
        assert run_.results is not None
        run_.results["A"]["Own funds requirement (illustrative)"] += 1.0
        self.assertTrue(any("own funds requirement" in f for f in rs.reconcile(run_, RATIO)))
        run_ = netted_run()
        assert run_.results is not None
        run_.results["A"]["RWA (illustrative)"] += 1.0
        self.assertTrue(any("RWA is not" in f for f in rs.reconcile(run_, RATIO)))
        self.assertTrue(rs.reconcile(netted_run(), RATIO * 2))

    def test_a_valid_netting_set_with_a_blank_figure_does_not_reconcile(self) -> None:
        run_ = netted_run()
        assert run_.results is not None
        run_.results["A"]["RWA (illustrative)"] = ""
        self.assertTrue(any("not a number" in f for f in rs.reconcile(run_, RATIO)))

    def test_a_netting_set_that_is_not_valid_shows_no_figure_and_no_position(self) -> None:
        for key in ("E* (EAD)", "RWA (illustrative)", "Sum E (lent)"):
            run_ = withheld_run()
            assert run_.results is not None
            run_.results["W"][key] = 0.0          # a zero would read as an exposure of 0
            self.assertTrue(any("shows 0.0" in f for f in rs.reconcile(run_, RATIO)), key)
        run_ = withheld_run()
        run_.positions = [{"NettingSetID": "W", "Kind": "TRANSACTION"}]
        self.assertTrue(any("Positions holds 1 row" in f for f in rs.reconcile(run_, RATIO)))

    def test_no_calculation_column_of_a_withheld_netting_set_may_hold_a_value(self) -> None:
        for key, value in (("Net exposure", 0.0), ("FX term", 123.0), ("Holding period T_M (BD)", 5.0),
                           ("N (issues)", 0.0), ("Risk weight key", "INST_CQS1")):
            run_ = withheld_run()
            assert run_.results is not None
            run_.results["W"][key] = value
            self.assertTrue(any(key in f for f in rs.reconcile(run_, RATIO)), key)
        run_ = withheld_run()
        assert run_.results is not None
        run_.results["W"].update({"Counterparty": "BANK", "Exposure class": "INST", "Regime": "CRR"})
        self.assertEqual(rs.reconcile(run_, RATIO), [])

    def test_a_positions_row_without_a_netting_set_on_results_is_found(self) -> None:
        run_ = netted_run()
        assert run_.positions is not None
        run_.positions.append({"NettingSetID": "ORPHAN", "Kind": "TRANSACTION", "E* (transaction)": 12345.0})
        self.assertTrue(any("'ORPHAN'" in f for f in rs.reconcile(run_, RATIO)))
        run_ = withheld_run()
        run_.positions = [{"NettingSetID": "OTHER", "Kind": "ISSUE"}]
        self.assertTrue(any("'OTHER'" in f for f in rs.reconcile(run_, RATIO)))

    def test_the_total_is_the_sum_of_the_valid_netting_sets_and_counts_them(self) -> None:
        for key in ("E* (EAD)", "RWA (illustrative)", "Own funds requirement (illustrative)"):
            run_ = netted_run()
            assert run_.results is not None
            run_.results["TOTAL CRR"][key] += 1.0
            self.assertTrue(any("total" in f for f in rs.reconcile(run_, RATIO)), key)
        run_ = netted_run()
        assert run_.results is not None
        run_.results["TOTAL CRR"]["Status"] = "0 of 1 netting set(s) VALID; 1 withheld"
        self.assertTrue(any("says 0 of 1 VALID" in f for f in rs.reconcile(run_, RATIO)))
        run_.results["TOTAL CRR"]["Status"] = "1 of 1 netting set(s) VALID; 999 withheld"
        self.assertTrue(any("999 withheld" in f for f in rs.reconcile(run_, RATIO)))
        run_.results["TOTAL CRR"]["Status"] = "fine"
        self.assertTrue(any("is not in the form" in f for f in rs.reconcile(run_, RATIO)))

    def test_a_missing_or_doubled_total_row_is_found(self) -> None:
        run_ = netted_run()
        assert run_.results is not None
        del run_.results["TOTAL CRR"]
        self.assertTrue(any("0 total row" in f for f in rs.reconcile(run_, RATIO)))

    def test_a_header_that_drops_the_word_illustrative_is_found(self) -> None:
        run_ = netted_run()
        assert run_.results is not None
        run_.results["A"]["RWA"] = 1.0
        self.assertTrue(any("illustrative" in f for f in rs.reconcile(run_, RATIO)))


def dashboard_shown(run: rs.ScenarioRun, state: object = True) -> dict[str, Any]:
    """Home and the Dashboard as they must read after this run: the figures of a completed run, or
    the state of another with no figure."""
    if state is not True:
        return {"state": state, "home_state": state, "figures": {"E* (EAD)": ""}}
    want = rs.dashboard_expected(run)
    return {**want, "home_state": "COMPLETED", "home_sets": f"VALID {want['VALID']}, INCOMPLETE 0",
            "top": [[ident, value or 0.0] for ident, value in want["top"]],
            "recon": {label: [*values, 0] for label, values in want["recon"].items()}, "figures": {}}


class DashboardTests(unittest.TestCase):
    def run_(self) -> rs.ScenarioRun:
        results: dict[str, dict[str, Any]] = {"NS-1": {"NettingSetID": "NS-1", "Status": "VALID", "Regime": "CRR", "Exposure class": "INST",
                            "E* (EAD)": 30.0},
                   "NS-2": {"NettingSetID": "NS-2", "Status": "VALID", "Regime": "CRR", "Exposure class": "CORP",
                            "E* (EAD)": 70.0},
                   "NS-3": {"NettingSetID": "NS-3", "Status": "INCOMPLETE: 1 of 1 transaction(s) rejected",
                            "Regime": "CRR", "Exposure class": "INST", "E* (EAD)": ""},
                   "TOTAL CRR": {"NettingSetID": "TOTAL CRR", "Status": "2 of 3 netting set(s) VALID; 1 withheld",
                                 "Regime": "CRR", "E* (EAD)": 100.0}}
        return rs.ScenarioRun("OK | x", [{"Severity": "ERROR"}, {"Severity": "INFO"}], results, [], [], [])

    def test_a_dashboard_that_follows_results_agrees(self) -> None:
        run_ = self.run_()
        run_.dashboard = dashboard_shown(run_)
        self.assertEqual(rs.dashboard_findings(run_), [])
        want = rs.dashboard_expected(run_)
        self.assertEqual((want["VALID"], want["withheld"], want["E*"]), (2, 1, 100.0))
        self.assertEqual([ident for ident, _ in want["top"]], ["NS-2", "NS-1"])
        self.assertEqual(want["class"]["INST"], [1, 30.0, 1])

    def test_a_netting_set_named_total_is_a_netting_set_and_the_total_row_is_not(self) -> None:
        run_ = self.run_()
        assert run_.results is not None
        run_.results["TOTAL CLIENT"] = {"NettingSetID": "TOTAL CLIENT", "MNA": "Y", "Status": "VALID", "Regime": "CRR",
                                        "Exposure class": "INST", "E* (EAD)": 5.0}
        want = rs.dashboard_expected(run_)
        self.assertEqual((want["VALID"], want["E*"]), (3, 105.0))
        self.assertEqual(want["class"]["INST"], [2, 35.0, 1])

    def test_a_withheld_netting_set_added_to_the_total_is_found(self) -> None:
        run_ = self.run_()
        run_.dashboard = dashboard_shown(run_)
        run_.dashboard["E*"] = 130.0
        self.assertTrue(any("E* 130.0" in f for f in rs.dashboard_findings(run_)))

    def test_the_largest_netting_sets_in_another_order_are_found(self) -> None:
        run_ = self.run_()
        run_.dashboard = dashboard_shown(run_)
        run_.dashboard["top"] = list(reversed(run_.dashboard["top"]))
        self.assertTrue(any("ten largest" in f for f in rs.dashboard_findings(run_)))

    def test_a_figure_after_a_stopped_run_is_found(self) -> None:
        run_ = rs.ScenarioRun("STOPPED | x", [], {}, [], [], [])
        run_.dashboard = dashboard_shown(run_, "STOPPED")
        self.assertEqual(rs.dashboard_findings(run_), [])
        run_.dashboard["figures"]["E* (EAD)"] = 0.0
        self.assertTrue(any("did not complete" in f for f in rs.dashboard_findings(run_)))
        run_.dashboard = dashboard_shown(run_, "COMPLETED")
        self.assertTrue(any("Home says" in f for f in rs.dashboard_findings(run_)))

    def test_an_unread_dashboard_is_a_finding(self) -> None:
        self.assertEqual(rs.dashboard_findings(self.run_()), ["Home or the Dashboard could not be read"])


class FakeEngine:
    """Answers every case with what it expects, so that a change can break exactly one."""

    def __init__(self, root: Path, fail: str | None = None, raises: bool = False) -> None:
        self.cases, _ = rs.load_function_cases(root)
        self.scenarios, _ = rs.load_scenarios(root)
        self.lifecycles, _ = rs.load_lifecycles(root)
        self.fail = fail
        self.raises = raises
        self.closed = False
        self.queue = list(self.scenarios)

    def version(self) -> str:
        return "fake 1.0"

    def run_functions(self, cases: Sequence[rs.FunctionCase]) -> str:
        parts = []
        for item in cases:
            if "error" in item.expect:
                text = f"ERROR {rs.ERROR_CODES[item.expect['error']]}"
            else:
                text = f"NUMBER {item.expect['number']!r}"
            if item.id == self.fail:
                text = "RAISED 9"
            parts.append(f"{item.id}={text};")
        return "".join(parts)

    def run_lifecycle(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                      phases: Sequence[rs.Phase]) -> tuple[list[rs.ScenarioRun], dict[int, rs.ScenarioRun]]:
        life = self.lifecycles.pop(0)
        if self.raises and life.id == self.fail:
            raise RuntimeError("UNO went away")
        runs = [self.answer(phase.expect) for phase in phases]
        if life.id == self.fail:
            runs[-1].results = {"STALE": {"Status": "VALID"}}  # a run that kept what an earlier one left
        return runs, {n: self.answer(phase.expect) for n, phase in enumerate(phases, 1) if phase.matches_fresh}

    def run_template(self) -> rs.ScenarioRun:
        run = rs.ScenarioRun("OK", [{"Severity": "ERROR", "Sheet": "Transactions", "Row": 48,
                                     "Message": "Asset type 'BOND' is not CASH, DEBT, EQUITY, GOLD, FUND or OTHER"}],
                             {}, [], [])
        run.shaded = [("tx-asset", 48)]
        return run

    def run_scenario(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                     steps: Sequence[Mapping[str, Any]], operation: str = "run") -> rs.ScenarioRun:
        if not self.queue:  # the reconciliation of each fixture: nothing written, nothing to disagree
            run = rs.ScenarioRun("OK", [], {}, [], [])
            run.dashboard = dashboard_shown(run)
            return run
        item = self.queue.pop(0)
        if self.raises and item.id == self.fail:
            raise RuntimeError("UNO went away")
        line = self.answer(item.expect)
        if item.id == self.fail:
            line.line = "BROKEN"
        return line

    @staticmethod
    def answer(expect: Mapping[str, Any]) -> rs.ScenarioRun:
        results: dict[str, dict[str, Any]] = {ns: {"Status": status} for ns, status in expect.get("statuses", {}).items()}
        for ns, value in expect.get("exposures", {}).items():
            results.setdefault(ns, {})["E* (EAD)"] = float(value)
        checks = [FakeEngine.line(c) for c in expect.get("checks", [])]
        transactions = [{"NettingSetID": ns} for ns, n in expect.get("transaction_rows", {}).items()
                        for _ in range(n)]
        source = f" | FX {expect['fx_source']}" if "fx_source" in expect else ""
        run = rs.ScenarioRun(expect["line"] + source + " | x", None if expect.get("checks_unreadable") else checks,
                             results, transactions, [], [])
        run.fx = [{"Currency Code": code, rs.FX_RATE_HEADER: float(rate)} for code, rate in
                  expect.get("fx_rates", {}).items()]
        for row in run.fx:
            row[rs.FX_RATE_FORMULA] = expect.get("fx_formulas", {}).get(row["Currency Code"])
        FakeEngine.reconcile(expect, run)
        run.loads = [{"line": want["line"] + " | x", "checks": [FakeEngine.line(c) for c in want.get("checks", [])]}
                     for want in expect.get("loads", [])]
        run.bank = {key: FakeEngine.bank_rows(rows) for key, rows in expect.get("bank", {}).items()}
        if expect.get("dashboard"):
            run.dashboard = dashboard_shown(run, expect["dashboard"])
        run.shaded = [(str(item["rule"]), int(item["row"])) for item in expect.get("shaded", [])]
        if run.checks is not None:  # the ERROR the engine writes on the row of each shaded cell
            run.checks += [coded({"Severity": "ERROR", "Sheet": rs.SHADING[rule].sheet, "Row": row,
                                  "Message": rs.SHADING[rule].message}) for rule, row in run.shaded]
        FakeEngine.text_ids(expect, run)
        if "print_header" in expect:  # the header the pattern describes, with a time stamp in its place
            run.print_header = re.sub(r"\\d\{4\}-\\d\{2\}-\\d\{2\} \\d\{2\}:\\d\{2\}:\\d\{2\}",
                                      "2026-12-17 10:30:00", expect["print_header"]).replace("\\|", "|")
        if "results_status" in expect:  # the status line the state names, its first words then the rest (#373)
            words = rs.RESULTS_STATUS[expect["results_status"]]
            run.results_status = f"{words}: the rest of the line" if words else ""
        return run

    @staticmethod
    def line(want: Mapping[str, Any]) -> dict[str, Any]:
        """The Checks line a check of a case describes: its severity, text, sheet, code and field."""
        row = {"Severity": want["severity"], "Sheet": want.get("sheet", ""), "Message": want.get("contains", "")}
        row |= {column: want[key] for key, column in (("code", "Code"), ("field", "Field")) if key in want}
        return coded(row)

    @staticmethod
    def text_ids(expect: Mapping[str, Any], run: rs.ScenarioRun) -> None:
        """A row holding, as text, each ID the text_ids expectation names (#413)."""
        for sheet, columns in expect.get("text_ids", {}).items():
            for column, ids in columns.items():
                for ident in ids:
                    if sheet == "Results" and run.results is not None:
                        run.results.setdefault(ident, {})[column] = ident
                    elif sheet == "Checks" and run.checks is not None:
                        run.checks.append(coded({"Severity": "INFO", "Sheet": "", "Message": "", column: ident}))
                    elif sheet in ("Positions", "LegCalc"):
                        rows = run.positions if sheet == "Positions" else run.legcalc
                        if rows is not None:
                            rows.append({column: ident})

    @staticmethod
    def bank_rows(rows: Any) -> list[dict[str, Any]]:
        """The rows of a bank expectation: its list, or as many rows as its count with those it names."""
        if not isinstance(rows, Mapping):
            return copy.deepcopy(list(rows))
        return [dict(rows.get(str(number), {})) for number in range(1, rows["count"] + 1)]

    @staticmethod
    def reconcile(expect: Mapping[str, Any], run: rs.ScenarioRun) -> None:
        """The reconciliation rows, lines and summary an expectation names, and filler rows of
        another ID that bring each class to its expected count."""
        for key in rs.RECON_SHEETS:
            rows: list[dict[str, Any]] = []
            ident = "NettingSetID" if key == "netting" else "TransactionID"
            for want in expect.get("recon", []):
                if want["sheet"] == key:
                    rows += [{ident: want.get("id", ""), "Figure": want.get("measure", ""),
                              "Result": want["result"], "Note": want.get("note", "")}
                             for _ in range(want.get("count", 1))]
            for cls, count in expect.get("recon_counts", {}).get(key, {}).items():
                shown = sum(1 for row in rows if row["Result"] == cls)
                rows += [{ident: "FILLER", "Figure": "", "Result": cls, "Note": ""}
                         for _ in range(count - shown)]
            run.recon[key] = rows
            run.recon_info[key] = expect.get("recon_info", {}).get(key, "")
        run.summary = copy.deepcopy(expect.get("summary", {}))

    def close(self) -> None:
        self.closed = True


class MainTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.ws = Workspace(Path(self._tmp.name))
        self.engines: list[FakeEngine] = []

    def main(self, fail: str | None = None, raises: bool = False) -> tuple[int, str]:
        def factory(root: Path, port: int) -> FakeEngine:
            engine = FakeEngine(root, fail, raises)
            self.engines.append(engine)
            return engine
        buffer = io.StringIO()
        with contextlib.redirect_stdout(buffer):
            status = rs.main(["--root", str(self.ws.root)], factory)
        return status, buffer.getvalue()

    def report(self) -> dict[str, Any]:
        report: dict[str, Any] = json.loads((self.ws.root / rs.DEFAULT_REPORT).read_text(encoding="utf-8"))
        return report

    def test_every_case_and_scenario_passing_exits_0_and_writes_the_report(self) -> None:
        status, out = self.main()
        self.assertEqual(status, 0, out)
        report = self.report()
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["totals"]["failed"], 0)
        self.assertGreater(report["totals"]["cases"], 50)
        self.assertGreater(report["totals"]["reconciliations"], 30)
        self.assertTrue(self.engines[0].closed)
        self.assertIn("SCENARIOS PASS", out)

    def test_one_function_case_that_raises_fails_the_run_and_only_it(self) -> None:
        status, out = self.main(fail="HP-14")
        self.assertEqual(status, 1)
        failed = [r["id"] for r in self.report()["results"] if r["status"] == "fail"]
        self.assertEqual(failed, ["HP-14"])
        self.assertIn("HP-14", out)

    def test_one_scenario_that_ends_differently_fails_the_run(self) -> None:
        status, _ = self.main(fail="params-regime-bcbs")
        self.assertEqual(status, 1)
        self.assertEqual([r["id"] for r in self.report()["results"] if r["status"] == "fail"],
                         ["params-regime-bcbs"])

    def test_a_lifecycle_that_keeps_a_stale_result_fails_the_run_and_only_it(self) -> None:
        status, _ = self.main(fail="valid-stopped-valid")
        self.assertEqual(status, 1)
        failed = [r["id"] for r in self.report()["results"] if r["status"] == "fail"]
        self.assertEqual(failed, ["valid-stopped-valid"])
        self.assertGreater(self.report()["totals"]["lifecycles"], 4)

    def test_an_exception_in_one_scenario_does_not_stop_the_others(self) -> None:
        status, _ = self.main(fail="params-regime-bcbs", raises=True)
        self.assertEqual(status, 1)
        results = self.report()["results"]
        self.assertEqual(sum(1 for r in results if r["status"] == "fail"), 1)
        self.assertTrue(any("RuntimeError" in f for r in results for f in r["failures"]))

    def test_a_malformed_file_fails_the_run_even_when_everything_passes(self) -> None:
        self.ws.edit(rs.FUNCTIONS, lambda data: data["cases"].append(copy.deepcopy(data["cases"][0])))
        status, _ = self.main()
        self.assertEqual(status, 1)
        self.assertTrue(self.report()["problems"])

    def test_an_engine_that_cannot_start_exits_2(self) -> None:
        def broken(root: Path, port: int) -> FakeEngine:
            raise OSError("no soffice")
        buffer = io.StringIO()
        with contextlib.redirect_stdout(buffer):
            self.assertEqual(rs.main(["--root", str(self.ws.root)], broken), 2)
        self.assertIn("cannot start the engine", buffer.getvalue())

    def test_the_report_is_the_same_for_the_same_run(self) -> None:
        self.main()
        first = self.report()
        self.main()
        second = self.report()
        first.pop("generated")
        second.pop("generated")
        self.assertEqual(first, second)


if __name__ == "__main__":
    unittest.main()
