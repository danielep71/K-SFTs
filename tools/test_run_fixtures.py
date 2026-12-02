"""Tests of run_fixtures.py: comparison, report, exit codes and ordering, without LibreOffice."""

from __future__ import annotations

import contextlib
import io
import json
import math
import shutil
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path
from typing import Any

import fixture_keys
import run_fixtures as rf

ROOT = Path(__file__).resolve().parents[1]
MAPPING = fixture_keys.load_mapping(ROOT)
AMOUNT = {"absolute": 1e-6, "relative": 1e-9}


def reference() -> dict[str, Any]:
    return {"class": "illustrative", "source": None, "locator": None, "derivation": "Why",
            "script": None, "derived_by": "T", "reviewed_by": None, "date": "2026-12-01"}


def number(quantity: str, value: float, ns: str = "NS", tx: str | None = None,
           unit: str = "EUR", tolerance: dict[str, float] | None = None) -> dict[str, Any]:
    return {"quantity": quantity, "netting_set": ns, "transaction": tx, "rule": "CRR.220.3",
            "value": value, "unit": unit, "tolerance": tolerance or dict(AMOUNT),
            "reference": reference()}


def text(quantity: str, value: str, ns: str = "NS") -> dict[str, Any]:
    return {"quantity": quantity, "netting_set": ns, "transaction": None, "rule": None,
            "text": value, "reference": reference()}


def fixture(case_id: str, ns: str, category: str = "nominal") -> dict[str, Any]:
    return {"schema_version": 1, "kind": "sft-fixture", "id": case_id, "synthetic": True,
            "description": "A test", "category": category, "calculation_currency_code": "EUR",
            "valuation_date": "2026-09-30",
            "netting_sets": [{"id": ns, "counterparty_id": "CP", "inputs": {
                "master_netting_agreement_flag": True, "counterparty_class_code": "INST"},
                "transactions": [{"id": f"{ns}-T", "product": "repo", "inputs": {
                    "start_date": "2026-09-01", "asset_code": "CASH", "market_value_amount": 1,
                    "currency_code": "EUR"}}],
                "collateral": []}]}


def expected_file(case_id: str, *outputs: dict[str, Any]) -> dict[str, Any]:
    return {"schema_version": 1, "kind": "sft-expected", "fixture": case_id, "regime": "CRR",
            "outputs": list(outputs)}


class Workspace:
    """A temporary root with the key tables and some cases."""

    def __init__(self, root: Path) -> None:
        self.root = root
        (root / "docs/methodology").mkdir(parents=True)
        shutil.copy(ROOT / fixture_keys.DOCUMENT, root / fixture_keys.DOCUMENT)
        (root / "tests/fixtures").mkdir(parents=True)
        (root / "tests/expected").mkdir(parents=True)

    def case(self, case_id: str, ns: str, *outputs: dict[str, Any], category: str = "nominal"
             ) -> None:
        (self.root / f"tests/fixtures/{case_id}.json").write_text(
            json.dumps(fixture(case_id, ns, category)), encoding="utf-8")
        (self.root / f"tests/expected/{case_id}.crr.json").write_text(
            json.dumps(expected_file(case_id, *outputs)), encoding="utf-8")


def row_of(output: dict[str, Any]) -> tuple[str, str | None, str, Any]:
    quantity = MAPPING.quantity(output["quantity"])
    assert quantity is not None
    return output["netting_set"], output["transaction"], quantity.column, output.get(
        "value", output.get("text"))


class EchoEngine:
    """A fake engine that shows, for each netting set, what the expected files say."""

    def __init__(self, ws: Workspace, change: Callable[[EchoEngine, str], None] | None = None) -> None:
        self.answers: dict[str, rf.EngineRun] = {}
        self.change = change
        self.closed = False
        self.runs: list[str] = []
        cases, _ = rf.load_cases(ws.root)
        for case in cases:
            assert case.expected is not None
            run = rf.EngineRun("OK | REGULATORY | errors 0 | warnings 0")
            for output in case.expected["outputs"]:
                ns, tx, column, value = row_of(output)
                if tx is None:
                    run.results.setdefault(ns, {"NettingSetID": ns})[column] = value
                else:
                    run.transactions.setdefault((ns, tx), {})[column] = value
            self.answers[case.fixture["netting_sets"][0]["id"]] = run

    def version(self) -> str:
        return "fake 1.0"

    def run(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables
            ) -> rf.EngineRun:
        ns = inputs.netting_sets[0]["id"]
        self.runs.append(ns)
        if self.change is not None:
            self.change(self, ns)
        return self.answers[ns]

    def close(self) -> None:
        self.closed = True


class CompareNumberTests(unittest.TestCase):
    def check(self, expected: float, actual: object, tolerance: dict[str, float] | None = None,
              non_negative: bool = False) -> rf.Comparison:
        return rf.compare_number(expected, actual, tolerance or dict(AMOUNT), non_negative)

    def test_bound_is_the_larger_of_absolute_and_relative(self) -> None:
        self.assertEqual(rf.tolerance_bound(1e6, AMOUNT), 1e-3)
        self.assertEqual(rf.tolerance_bound(1.0, AMOUNT), 1e-6)
        self.assertEqual(rf.tolerance_bound(0.0, AMOUNT), 1e-6)
        self.assertEqual(rf.tolerance_bound(-1e6, AMOUNT), 1e-3)

    def test_inside_on_and_outside_the_bound(self) -> None:
        tolerance = {"absolute": 0.5, "relative": 0.0}
        self.assertEqual(self.check(100, 100.5, tolerance).status, "pass")   # exactly on the bound
        self.assertEqual(self.check(100, 99.5, tolerance).status, "pass")
        self.assertEqual(self.check(100, 100.5000001, tolerance).status, "fail")
        self.assertEqual(self.check(100, 99.4999, tolerance).status, "fail")

    def test_the_relative_term_governs_large_values_and_the_absolute_one_small(self) -> None:
        self.assertEqual(self.check(1e9, 1e9 + 0.9).status, "pass")        # 1e-9 x 1e9 = 1
        self.assertEqual(self.check(1e9, 1e9 + 1.1).status, "fail")
        self.assertEqual(self.check(0.0, 9e-7).status, "pass")              # absolute only at 0
        self.assertEqual(self.check(0.0, 2e-6).status, "fail")
        self.assertEqual(self.check(1e-3, 1e-3 + 2e-6).status, "fail")      # relative is 1e-12

    def test_exact_comparison_with_both_bounds_zero(self) -> None:
        exact = {"absolute": 0.0, "relative": 0.0}
        self.assertEqual(self.check(5, 5.0, exact).status, "pass")
        self.assertEqual(self.check(5, 5.000000000001, exact).status, "fail")
        self.assertEqual(self.check(0, 0.0, exact).status, "pass")
        self.assertEqual(self.check(0, 1e-300, exact).status, "fail")

    def test_the_outcome_describes_the_difference(self) -> None:
        result = self.check(100.0, 100.25, {"absolute": 0.1, "relative": 0.0})
        self.assertEqual((result.status, result.difference, result.bound), ("fail", 0.25, 0.1))
        self.assertIn("0.25", result.detail)
        result = self.check(100.0, 100.0)
        self.assertEqual((result.status, result.difference, result.detail), ("pass", 0.0, ""))

    def test_a_missing_or_wrong_type_value_fails(self) -> None:
        values: list[object] = [None, "", "100", True, [100], {}]
        for actual in values:
            self.assertEqual(self.check(100, actual).status, "fail", repr(actual))

    def test_a_non_finite_value_fails_even_if_the_bound_could_be_huge(self) -> None:
        wide = {"absolute": 1e300, "relative": 0.0}
        for actual in (math.nan, math.inf, -math.inf):
            result = self.check(100, actual, wide)
            self.assertEqual(result.status, "fail", repr(actual))
            self.assertIn("not finite", result.detail)

    def test_a_negative_value_fails_before_tolerance_when_it_must_not_be(self) -> None:
        result = self.check(0.0, -1e-12, non_negative=True)
        self.assertEqual(result.status, "fail")
        self.assertIn("negative", result.detail)
        self.assertEqual(self.check(0.0, -1e-12, non_negative=False).status, "pass")
        self.assertEqual(self.check(0.0, 0.0, non_negative=True).status, "pass")
        self.assertEqual(self.check(0.0, -0.0, non_negative=True).status, "pass")

    def test_integers_compare_as_numbers(self) -> None:
        self.assertEqual(self.check(5, 5).status, "pass")
        self.assertEqual(self.check(5.0, 6).status, "fail")


class CompareTextTests(unittest.TestCase):
    def test_text_is_compared_exactly(self) -> None:
        self.assertEqual(rf.compare_text("VALID", "VALID").status, "pass")
        for actual in ("valid", "VALID ", " VALID", "VALID.", "", None, 1, "INVALID"):
            self.assertEqual(rf.compare_text("VALID", actual).status, "fail", repr(actual))
        self.assertEqual(rf.compare_text("INVALID: 1 input error(s)",
                                         "INVALID: 1 input error(s)").status, "pass")
        self.assertEqual(rf.compare_text("INVALID: 1 input error(s)",
                                         "INVALID: 2 input error(s)").status, "fail")

    def test_a_text_has_no_difference_or_bound(self) -> None:
        result = rf.compare_text("A", "B")
        self.assertIsNone(result.difference)
        self.assertIsNone(result.bound)
        self.assertIn("'B'", result.detail)


class ActualValueTests(unittest.TestCase):
    def setUp(self) -> None:
        self.run_ = rf.EngineRun("OK | REGULATORY | errors 0 | warnings 0",
                                 {"NS": {"Status": "VALID", "E* (EAD)": 12.5}},
                                 {("NS", "T1"): {"E* (transaction)": 3.0}})

    def quantity(self, name: str) -> fixture_keys.Quantity:
        found = MAPPING.quantity(name)
        assert found is not None
        return found

    def test_results_and_transaction_rows(self) -> None:
        out = {"netting_set": "NS", "transaction": None}
        self.assertEqual(rf.actual_value(out, self.quantity("fully_adjusted_exposure_amount"),
                                         self.run_), 12.5)
        tx = {"netting_set": "NS", "transaction": "T1"}
        self.assertEqual(rf.actual_value(tx, self.quantity(
            "transaction_fully_adjusted_exposure_amount"), self.run_), 3.0)

    def test_missing_rows_and_columns_give_none(self) -> None:
        quantity = self.quantity("fully_adjusted_exposure_amount")
        self.assertIsNone(rf.actual_value({"netting_set": "OTHER", "transaction": None}, quantity,
                                          self.run_))
        self.assertIsNone(rf.actual_value({"netting_set": "NS", "transaction": None},
                                          self.quantity("net_exposure_amount"), self.run_))
        self.assertIsNone(rf.actual_value({"netting_set": "NS", "transaction": "T9"}, self.quantity(
            "transaction_fully_adjusted_exposure_amount"), self.run_))

    def test_a_stopped_run_is_the_status_of_every_netting_set(self) -> None:
        stopped = rf.EngineRun("STOPPED | REGULATORY | errors 1 | warnings 0")
        status = self.quantity("netting_set_status")
        self.assertEqual(rf.actual_value({"netting_set": "ANY", "transaction": None}, status,
                                         stopped), "STOPPED")
        self.assertIsNone(rf.actual_value({"netting_set": "ANY", "transaction": None},
                                          self.quantity("fully_adjusted_exposure_amount"), stopped))


class CompareOutputTests(unittest.TestCase):
    def test_a_number_records_expected_actual_difference_and_tolerance(self) -> None:
        run = rf.EngineRun("OK", {"NS": {"E* (EAD)": 100.0000001}})
        record = rf.compare_output(number("fully_adjusted_exposure_amount", 100.0), MAPPING, run)
        self.assertEqual(record["status"], "pass")
        self.assertEqual((record["expected"], record["actual"], record["unit"], record["rule"],
                          record["reference_class"]), (100.0, 100.0000001, "EUR", "CRR.220.3",
                                                       "illustrative"))
        self.assertAlmostEqual(record["difference"], 1e-7, places=12)
        self.assertEqual(record["tolerance"], {"absolute": 1e-6, "relative": 1e-9, "bound": 1e-6})

    def test_a_quantity_outside_the_table_fails(self) -> None:
        record = rf.compare_output(number("unknown_quantity", 1.0), MAPPING, rf.EngineRun("OK"))
        self.assertEqual(record["status"], "fail")
        self.assertIn("not in the output table", record["detail"])

    def test_a_missing_value_fails_and_is_shown_as_none(self) -> None:
        record = rf.compare_output(number("fully_adjusted_exposure_amount", 1.0), MAPPING,
                                   rf.EngineRun("OK"))
        self.assertEqual((record["status"], record["actual"], record["difference"]),
                         ("fail", None, None))

    def test_a_text_output_has_no_tolerance(self) -> None:
        run = rf.EngineRun("OK", {"NS": {"Status": "VALID"}})
        record = rf.compare_output(text("netting_set_status", "VALID"), MAPPING, run)
        self.assertEqual((record["status"], record["expected"], record["actual"],
                          record["tolerance"]), ("pass", "VALID", "VALID", None))


class ReportTests(unittest.TestCase):
    def results(self) -> list[rf.CaseResult]:
        good = {"status": "pass", "reference_class": "illustrative"}
        bad = {"status": "fail", "reference_class": "illustrative"}
        return [rf.CaseResult("b-case", "nominal", "OK", [good, bad]),
                rf.CaseResult("a-case", "boundary", "OK", [good]),
                rf.CaseResult("c-case", "invalid", "", [], "EngineError: boom")]

    def context(self) -> dict[str, Any]:
        return {"commit": "abc", "dirty": False, "engine": {"name": "fake", "version": "1"},
                "tools": {"python": "3.13"}}

    def test_cases_are_ordered_by_id_whatever_the_run_order(self) -> None:
        report = rf.build_report(self.results(), [], self.context(), "2026-12-01T00:00:00Z")
        self.assertEqual([c["id"] for c in report["cases"]], ["a-case", "b-case", "c-case"])
        again = rf.build_report(list(reversed(self.results())), [], self.context(),
                                "2026-12-01T00:00:00Z")
        self.assertEqual(report, again)

    def test_totals_and_classes(self) -> None:
        report = rf.build_report(self.results(), [], self.context(), "g")
        totals = report["totals"]
        self.assertEqual((totals["cases"], totals["cases_passed"], totals["cases_failed"]),
                         (3, 1, 2))
        self.assertEqual((totals["outputs"], totals["outputs_passed"], totals["outputs_failed"]),
                         (3, 2, 1))
        self.assertEqual(totals["by_reference_class"],
                         {"illustrative": {"outputs": 3, "passed": 2, "failed": 1}})
        self.assertEqual(report["status"], "FAIL")
        self.assertEqual([c["status"] for c in report["cases"]], ["pass", "fail", "fail"])

    def test_a_case_without_outputs_or_with_an_error_does_not_pass(self) -> None:
        good = {"status": "pass", "reference_class": "illustrative"}
        self.assertFalse(rf.CaseResult("x", "nominal", "OK", []).passed)
        self.assertFalse(rf.CaseResult("x", "nominal", "OK", [good], "error").passed)
        self.assertTrue(rf.CaseResult("x", "nominal", "OK", [good]).passed)

    def test_pass_needs_every_case_and_no_unmatched_expected_file(self) -> None:
        good = {"status": "pass", "reference_class": "illustrative"}
        ok = [rf.CaseResult("a", "nominal", "OK", [good])]
        self.assertEqual(rf.build_report(ok, [], self.context(), "g")["status"], "PASS")
        self.assertEqual(rf.build_report(ok, ["orphan.crr.json"], self.context(), "g")["status"],
                         "FAIL")
        self.assertEqual(rf.build_report([], [], self.context(), "g")["status"], "FAIL")

    def test_the_generated_field_is_the_only_wall_clock_field(self) -> None:
        one = rf.build_report(self.results(), [], self.context(), "2026-12-01T00:00:00Z")
        two = rf.build_report(self.results(), [], self.context(), "2027-01-01T12:34:56Z")
        self.assertNotEqual(one["generated"], two["generated"])
        del one["generated"], two["generated"]
        self.assertEqual(one, two)
        self.assertEqual(list(rf.build_report([], [], self.context(), "g"))[-1], "generated")


class MainTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.ws = Workspace(Path(directory.name))
        self.ws.case("illustrative-b", "NS-B",
                     number("fully_adjusted_exposure_amount", 125.5, "NS-B"),
                     text("netting_set_status", "VALID", "NS-B"))
        self.ws.case("illustrative-a", "NS-A",
                     text("netting_set_status", "INVALID: 1 input error(s)", "NS-A"),
                     category="invalid")
        self.report_path = self.ws.root / "out/report.json"

    def main(self, factory: Callable[[Path, int], rf.Engine] | None = None) -> tuple[int, str]:
        engines: list[EchoEngine] = []

        def make(root: Path, port: int) -> rf.Engine:
            engine = EchoEngine(self.ws)
            engines.append(engine)
            return engine

        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = rf.main(["--root", str(self.ws.root), "--report", str(self.report_path)],
                           factory or make)
        self.engines = engines
        return code, out.getvalue()

    def report(self) -> dict[str, Any]:
        loaded: dict[str, Any] = json.loads(self.report_path.read_text(encoding="utf-8"))
        return loaded

    def test_every_case_passing_exits_zero_and_writes_the_report(self) -> None:
        code, output = self.main()
        self.assertEqual(code, 0, output)
        self.assertIn("FIXTURES PASS", output)
        self.assertIn("illustrative: 3 of 3 output(s) passed", output)
        self.assertIn("every output is illustrative", output)
        report = self.report()
        self.assertEqual(report["status"], "PASS")
        self.assertEqual([c["id"] for c in report["cases"]], ["illustrative-a", "illustrative-b"])
        self.assertEqual(report["engine"]["version"], "fake 1.0")
        self.assertTrue(self.engines[0].closed)
        self.assertEqual(self.engines[0].runs, ["NS-A", "NS-B"])

    def test_the_report_has_the_documented_shape(self) -> None:
        self.main()
        report = self.report()
        self.assertEqual(list(report), ["schema_version", "kind", "status", "commit", "dirty",
                                        "engine", "tools", "note", "totals",
                                        "unmatched_expected_files", "cases", "generated"])
        case = report["cases"][1]
        self.assertEqual(list(case), ["id", "category", "status", "engine_result", "error",
                                      "outputs"])
        output = case["outputs"][0]
        self.assertEqual(list(output), ["quantity", "netting_set", "transaction", "rule",
                                        "reference_class", "unit", "expected", "actual",
                                        "difference", "tolerance", "status", "detail"])
        self.assertEqual((output["quantity"], output["expected"], output["actual"],
                          output["difference"], output["status"]),
                         ("fully_adjusted_exposure_amount", 125.5, 125.5, 0.0, "pass"))
        self.assertEqual(report["totals"]["by_reference_class"]["illustrative"]["outputs"], 3)

    def test_two_runs_give_the_same_report_apart_from_generated(self) -> None:
        self.main()
        first = self.report()
        self.main()
        second = self.report()
        del first["generated"], second["generated"]
        self.assertEqual(first, second)

    def test_the_engine_is_built_for_the_root_whose_fixtures_run(self) -> None:
        seen: list[Path] = []

        def factory(root: Path, port: int) -> EchoEngine:
            seen.append(root)
            return EchoEngine(self.ws)

        self.main(factory)
        self.assertEqual(seen, [self.ws.root.resolve()])

    def test_a_wrong_value_exits_one_and_names_the_output(self) -> None:
        def wrong(engine: EchoEngine, ns: str) -> None:
            if ns == "NS-B":
                engine.answers[ns].results[ns]["E* (EAD)"] = 125.6

        code, output = self.main(lambda root, port: EchoEngine(self.ws, wrong))
        self.assertEqual(code, 1)
        self.assertIn("FIXTURES FAIL", output)
        self.assertIn("FAIL  illustrative-b", output)
        self.assertIn("fully_adjusted_exposure_amount NS-B", output)
        self.assertIn("PASS  illustrative-a", output)
        report = self.report()
        self.assertEqual(report["status"], "FAIL")
        self.assertEqual(report["cases"][1]["outputs"][0]["difference"], 125.6 - 125.5)

    def test_a_wrong_text_exits_one(self) -> None:
        def wrong(engine: EchoEngine, ns: str) -> None:
            if ns == "NS-A":
                engine.answers[ns].results[ns]["Status"] = "VALID"

        code, _ = self.main(lambda root, port: EchoEngine(self.ws, wrong))
        self.assertEqual(code, 1)

    def test_an_engine_error_fails_that_case_and_the_others_still_run(self) -> None:
        def boom(engine: EchoEngine, ns: str) -> None:
            if ns == "NS-A":
                raise rf.EngineError("the template changed")

        code, output = self.main(lambda root, port: EchoEngine(self.ws, boom))
        self.assertEqual(code, 1)
        self.assertIn("error: EngineError: the template changed", output)
        report = self.report()
        self.assertEqual([c["status"] for c in report["cases"]], ["fail", "pass"])
        self.assertEqual(report["cases"][0]["error"], "EngineError: the template changed")

    def test_a_fixture_the_workbook_cannot_take_fails_its_case(self) -> None:
        path = self.ws.root / "tests/fixtures/illustrative-a.json"
        data = json.loads(path.read_text(encoding="utf-8"))
        data["netting_sets"][0]["collateral"] = [{"id": "C", "transaction_id": "X", "inputs": {}}]
        path.write_text(json.dumps(data), encoding="utf-8")
        code, output = self.main(lambda root, port: EchoEngine(self.ws))
        self.assertEqual(code, 1)
        self.assertIn("FixtureError", output)

    def test_a_fixture_without_an_expected_file_fails(self) -> None:
        (self.ws.root / "tests/expected/illustrative-a.crr.json").unlink()
        engine = EchoEngine.__new__(EchoEngine)  # the echo needs every expected file
        engine.answers, engine.change, engine.closed, engine.runs = {}, None, False, []
        code, output = self.main(lambda root, port: engine)
        self.assertEqual(code, 1)
        self.assertIn("illustrative-a.crr.json does not exist", output)

    def test_an_expected_file_without_a_fixture_fails_the_run(self) -> None:
        shutil.copy(self.ws.root / "tests/expected/illustrative-a.crr.json",
                    self.ws.root / "tests/expected/illustrative-gone.crr.json")
        code, output = self.main()
        self.assertEqual(code, 1)
        self.assertIn("illustrative-gone.crr.json: expected file with no fixture", output)
        self.assertEqual(self.report()["unmatched_expected_files"], ["illustrative-gone.crr.json"])

    def test_an_expected_file_of_another_regime_fails_its_case(self) -> None:
        shutil.copy(self.ws.root / "tests/expected/illustrative-a.crr.json",
                    self.ws.root / "tests/expected/illustrative-a.bcbs.json")
        code, output = self.main()
        self.assertEqual(code, 1)
        self.assertIn("regime other than crr", output)

    def test_no_fixture_exits_two(self) -> None:
        for path in (self.ws.root / "tests/fixtures").glob("*.json"):
            path.unlink()
        code, output = self.main()
        self.assertEqual(code, 2)
        self.assertIn("no fixture", output)
        self.assertFalse(self.report_path.exists())

    def test_an_engine_that_cannot_start_exits_two(self) -> None:
        def broken(root: Path, port: int) -> rf.Engine:
            raise OSError("soffice not found")

        code, output = self.main(broken)
        self.assertEqual(code, 2)
        self.assertIn("cannot start the engine: OSError: soffice not found", output)

    def test_the_engine_is_closed_even_when_a_case_raises_past_the_runner(self) -> None:
        engine = EchoEngine(self.ws)

        def broken_version() -> str:
            raise RuntimeError("lost")

        engine.version = broken_version  # type: ignore[method-assign]
        with self.assertRaises(RuntimeError), contextlib.redirect_stdout(io.StringIO()):
            rf.main(["--root", str(self.ws.root), "--report", str(self.report_path)],
                    lambda root, port: engine)
        self.assertTrue(engine.closed)

    def test_relative_report_paths_are_under_the_root(self) -> None:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = rf.main(["--root", str(self.ws.root), "--report", "test-results/r.json"],
                           lambda root, port: EchoEngine(self.ws))
        self.assertEqual(code, 0)
        self.assertTrue((self.ws.root / "test-results/r.json").is_file())


class RepositoryCasesTests(unittest.TestCase):
    """The repository's own cases, with an engine that repeats the expected files."""

    def test_every_case_loads_with_its_expected_file(self) -> None:
        cases, orphans = rf.load_cases(ROOT)
        self.assertEqual(orphans, [])
        self.assertGreaterEqual(len(cases), 19)
        for case in cases:
            self.assertIsNone(case.problem, case.id)
            self.assertIsNotNone(case.expected, case.id)
            self.assertEqual(len(case.fixture["netting_sets"]), 1, case.id)

    def test_the_runner_reads_every_expected_output_of_the_repository(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            shutil.copytree(ROOT / "tests", root / "tests", ignore=shutil.ignore_patterns("*.py"))
            (root / "docs/methodology").mkdir(parents=True)
            shutil.copy(ROOT / fixture_keys.DOCUMENT, root / fixture_keys.DOCUMENT)
            ws = Workspace.__new__(Workspace)
            ws.root = root
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                code = rf.main(["--root", str(root), "--report", "r.json"],
                               lambda root, port: EchoEngine(ws))
            self.assertEqual(code, 0, out.getvalue())
            report = json.loads((root / "r.json").read_text(encoding="utf-8"))
            self.assertEqual(report["totals"]["by_reference_class"].keys(), {"illustrative"})
            self.assertEqual(report["totals"]["outputs_failed"], 0)
            # a change to one expected number is found
            path = root / "tests/expected/illustrative-over-collateralised.crr.json"
            data = json.loads(path.read_text(encoding="utf-8"))
            engine = EchoEngine(ws)
            for output in data["outputs"]:
                if output["quantity"] == "collateral_sum_amount":
                    output["value"] = output["value"] + 1
            path.write_text(json.dumps(data), encoding="utf-8")
            with contextlib.redirect_stdout(io.StringIO()):
                code = rf.main(["--root", str(root), "--report", "r.json"], lambda _root, _port: engine)
            self.assertEqual(code, 1)

    def test_workbook_values_are_cell_values(self) -> None:
        self.assertEqual(rf.serial("2026-09-30"), 46295.0)
        self.assertEqual(rf.serial("1899-12-30"), 0.0)
        self.assertIsNone(rf.cell_value("", "text"))
        self.assertIsNone(rf.cell_value(None, "date"))
        self.assertEqual(rf.cell_value(3, "count"), 3.0)
        self.assertEqual(rf.cell_value("Y", "flag"), "Y")
        self.assertEqual(rf.cell_value("2025-01-01", "date"), 45658.0)


if __name__ == "__main__":
    unittest.main()
