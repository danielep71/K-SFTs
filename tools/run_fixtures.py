#!/usr/bin/env python3
"""Run the numerical fixtures against the engine and compare every expected output.

For each case of tests/fixtures/ it loads the fixture into the input sheets of the
template (src/workbook/SFT_Template.xlsx) in a headless LibreOffice, runs the exported VBA
engine (M_Main.RunSFT_Silent, the harness of tools/lo_regression.py), reads Results and
Positions, and compares each output of tests/expected/<case>.crr.json with its stated
tolerance: |actual - expected| <= max(absolute, relative x |expected|) for a number, equality
for a text (docs/methodology/TEST_CASES.md). The comparison is exact to the bound, never
looser, and a missing value fails.

It writes a machine-readable report (default test-results/fixture-run.json) and exits 0 only
when every output of every case passes. LibreOffice in VBA compatibility mode is not Excel:
this run is not Excel evidence. Every expected value here is class `illustrative`, produced
by tests/derivations/sft_reference.py; the report keeps the classes apart and none of it
validates a rule.

Usage: python tools/run_fixtures.py [--report PATH]
Needs LibreOffice (soffice), its Python UNO bridge and openpyxl (the harness of lo_regression).
"""

from __future__ import annotations

import argparse
import datetime
import json
import math
import platform
import subprocess
import sys
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol

import fixture_keys

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = Path("tests/fixtures")
EXPECTED = Path("tests/expected")
PARAMETERS = Path("tests/derivations/prototype/demo-portfolio.json")
DEFAULT_REPORT = Path("test-results/fixture-run.json")
REGIME = "crr"
STOPPED = "STOPPED"
# The parameters the cases set; every other one is the template's and is checked against the
# reference's parameter set before a case runs.
CASE_PARAMETERS = frozenset({"AsOfDate", "ReportingCcy", "Regime"})
NOTE = ("Illustrative results are reported separately and never count as validation "
        "(docs/methodology/TEST_CASES.md, Reference classes). LibreOffice in VBA compatibility "
        "mode is not Excel evidence.")


class EngineError(RuntimeError):
    """The engine or the template could not be driven as the runner needs."""


@dataclass
class EngineRun:
    """What one run of the engine left in the workbook."""

    line: str
    results: dict[str, dict[str, Any]] = field(default_factory=dict)
    transactions: dict[tuple[str, str], dict[str, Any]] = field(default_factory=dict)


class Engine(Protocol):
    """The workbook engine as the runner needs it; tests supply a fake."""

    def version(self) -> str: ...

    def run(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables) -> EngineRun:
        ...

    def close(self) -> None: ...


@dataclass
class Case:
    """A fixture, its expected files by regime, and what is wrong with the pair."""

    id: str
    category: str
    fixture: dict[str, Any]
    expected: dict[str, Any] | None
    problem: str | None = None


@dataclass(frozen=True)
class Comparison:
    status: str
    difference: float | None
    bound: float | None
    detail: str


@dataclass
class CaseResult:
    id: str
    category: str
    line: str
    outputs: list[dict[str, Any]]
    error: str | None = None

    @property
    def passed(self) -> bool:
        return self.error is None and bool(self.outputs) and all(
            output["status"] == "pass" for output in self.outputs)


def is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def tolerance_bound(expected: float, tolerance: Mapping[str, float]) -> float:
    """max(absolute, relative x |expected|), the bound of TEST_CASES.md, Tolerance."""
    return max(tolerance["absolute"], tolerance["relative"] * abs(expected))


def compare_number(expected: float, actual: object, tolerance: Mapping[str, float],
                   non_negative: bool) -> Comparison:
    """Compare a number: a missing, non-numeric or non-finite value fails, as does a negative
    one for a quantity that must not be negative, before any tolerance applies."""
    bound = tolerance_bound(expected, tolerance)
    if isinstance(actual, bool) or not isinstance(actual, (int, float)):
        return Comparison("fail", None, bound, f"no numeric value in the workbook ({actual!r})")
    value = float(actual)
    if not math.isfinite(value):
        return Comparison("fail", None, bound, f"the workbook value {value!r} is not finite")
    if non_negative and value < 0:
        return Comparison("fail", abs(value - expected), bound,
                          f"{value!r} is negative, which this quantity must not be")
    difference = abs(value - expected)
    if difference <= bound:
        return Comparison("pass", difference, bound, "")
    return Comparison("fail", difference, bound, f"differs by {difference!r}, more than {bound!r}")


def compare_text(expected: str, actual: object) -> Comparison:
    if actual == expected:
        return Comparison("pass", None, None, "")
    return Comparison("fail", None, None, f"the workbook shows {actual!r}")


def actual_value(output: Mapping[str, Any], quantity: fixture_keys.Quantity,
                 run: EngineRun) -> object:
    """The workbook's value for an expected output, or None when it shows none."""
    netting_set = output["netting_set"]
    if quantity.field == "status" and run.line.split(" ")[0] == STOPPED:
        return STOPPED
    if quantity.source == "Results":
        row = run.results.get(netting_set)
    else:
        row = run.transactions.get((netting_set, str(output["transaction"])))
    return None if row is None else row.get(quantity.column)


def compare_output(output: Mapping[str, Any], mapping: fixture_keys.KeyTables,
                   run: EngineRun) -> dict[str, Any]:
    """Compare one expected output with the run and describe the outcome."""
    quantity = mapping.quantity(output["quantity"])
    reference = output.get("reference") or {}
    record: dict[str, Any] = {
        "quantity": output["quantity"], "netting_set": output["netting_set"],
        "transaction": output["transaction"], "rule": output["rule"],
        "reference_class": reference.get("class"), "unit": output.get("unit"),
        "expected": output.get("value", output.get("text")), "actual": None,
        "difference": None, "tolerance": output.get("tolerance"), "status": "fail", "detail": ""}
    if quantity is None:
        record["detail"] = "the quantity is not in the output table of TEST_CASES.md"
        return record
    actual = actual_value(output, quantity, run)
    record["actual"] = actual if is_number(actual) or isinstance(actual, str) else None
    if "text" in output:
        comparison = compare_text(output["text"], actual)
    else:
        comparison = compare_number(output["value"], actual, output["tolerance"],
                                    quantity.domain == "non-negative")
        if comparison.bound is not None:
            record["tolerance"] = {**output["tolerance"], "bound": comparison.bound}
    record.update(status=comparison.status, difference=comparison.difference,
                  detail=comparison.detail)
    return record


def evaluate(case: Case, run: EngineRun, mapping: fixture_keys.KeyTables) -> CaseResult:
    assert case.expected is not None
    outputs = [compare_output(output, mapping, run) for output in case.expected["outputs"]]
    return CaseResult(case.id, case.category, run.line, outputs)


def load_cases(root: Path) -> tuple[list[Case], list[str]]:
    """Every fixture with its crr expected file, and the expected files that have no fixture."""
    cases = []
    stems = set()
    for path in sorted((root / FIXTURES).glob("*.json")):
        fixture = json.loads(path.read_text(encoding="utf-8"))
        stems.add(path.stem)
        expected_path = root / EXPECTED / f"{path.stem}.{REGIME}.json"
        expected = None
        problem = None
        if expected_path.is_file():
            expected = json.loads(expected_path.read_text(encoding="utf-8"))
        else:
            problem = f"{EXPECTED.as_posix()}/{expected_path.name} does not exist"
        others = sorted((root / EXPECTED).glob(f"{path.stem}.*.json"))
        if any(other != expected_path for other in others):
            problem = problem or "an expected file of a regime other than crr exists; the " \
                                 "workbook calculates CRR only"
        cases.append(Case(path.stem, str(fixture.get("category")), fixture, expected, problem))
    orphans = [path.name for path in sorted((root / EXPECTED).glob("*.json"))
               if path.name.split(".")[0] not in stems]
    return cases, orphans


def run_case(case: Case, engine: Engine, mapping: fixture_keys.KeyTables) -> CaseResult:
    """Run one case; whatever goes wrong becomes the case's error, never an exception."""
    if case.problem is not None or case.expected is None:
        return CaseResult(case.id, case.category, "", [], case.problem or "no expected file")
    try:
        inputs = fixture_keys.prototype_inputs(case.fixture, mapping)
        run = engine.run(inputs, mapping)
        return evaluate(case, run, mapping)
    except Exception as error:  # a UNO error is an Exception subclass; one case must not stop the rest
        return CaseResult(case.id, case.category, "", [], f"{type(error).__name__}: {error}")


def summarise(results: Sequence[CaseResult]) -> dict[str, Any]:
    """Totals of cases and outputs, and the outputs by reference class."""
    classes: dict[str, dict[str, int]] = {}
    for result in results:
        for output in result.outputs:
            entry = classes.setdefault(str(output["reference_class"]),
                                       {"outputs": 0, "passed": 0, "failed": 0})
            entry["outputs"] += 1
            entry["passed" if output["status"] == "pass" else "failed"] += 1
    outputs = sum(e["outputs"] for e in classes.values())
    passed = sum(e["passed"] for e in classes.values())
    return {"cases": len(results), "cases_passed": sum(r.passed for r in results),
            "cases_failed": sum(not r.passed for r in results), "outputs": outputs,
            "outputs_passed": passed, "outputs_failed": outputs - passed,
            "by_reference_class": {name: classes[name] for name in sorted(classes)}}


def build_report(results: Sequence[CaseResult], orphans: Sequence[str], context: Mapping[str, Any],
                 generated: str) -> dict[str, Any]:
    """The report, in deterministic order; `generated` is the only wall-clock field."""
    ordered = sorted(results, key=lambda r: r.id)
    totals = summarise(ordered)
    passed = bool(ordered) and totals["cases_failed"] == 0 and not orphans
    return {
        "schema_version": 1, "kind": "sft-fixture-run",
        "status": "PASS" if passed else "FAIL",
        "commit": context["commit"], "dirty": context["dirty"],
        "engine": context["engine"], "tools": context["tools"],
        "note": NOTE, "totals": totals, "unmatched_expected_files": sorted(orphans),
        "cases": [{"id": r.id, "category": r.category, "status": "pass" if r.passed else "fail",
                   "engine_result": r.line, "error": r.error, "outputs": r.outputs}
                  for r in ordered],
        "generated": generated}


def git_state(root: Path) -> tuple[str, bool | None]:
    """The commit and whether the tree has changes; ("unknown", None) outside a checkout."""
    try:
        sha = subprocess.run(["git", "-C", str(root), "rev-parse", "HEAD"], capture_output=True,
                             text=True, check=True).stdout.strip()
        dirty = bool(subprocess.run(["git", "-C", str(root), "status", "--porcelain"],
                                    capture_output=True, text=True, check=True).stdout.strip())
    except (OSError, subprocess.CalledProcessError):
        return "unknown", None
    return sha, dirty


def render_summary(report: Mapping[str, Any], path: Path | None) -> str:
    totals = report["totals"]
    lines = [f"fixtures: {totals['cases']} case(s), {totals['outputs']} output(s) against "
             f"{report['engine']['name']} {report['engine']['version']}"]
    for case in report["cases"]:
        lines.append(f"  {case['status'].upper()}  {case['id']}  ({len(case['outputs'])} output(s))")
        if case["error"]:
            lines.append(f"      error: {case['error']}")
        lines.extend(f"      {o['quantity']} {o['netting_set']} {o['transaction'] or ''}: "
                     f"expected {o['expected']!r}, actual {o['actual']!r}: {o['detail']}"
                     for o in case["outputs"] if o["status"] != "pass")
    for name in report["unmatched_expected_files"]:
        lines.append(f"  FAIL  {name}: expected file with no fixture")
    for name, entry in totals["by_reference_class"].items():
        lines.append(f"{name}: {entry['passed']} of {entry['outputs']} output(s) passed")
    published = {"published", "independent"} & set(totals["by_reference_class"])
    lines.append("no rule is validated by this run: " + ("see the classes above" if published
                 else "every output is illustrative"))
    if path is not None:
        lines.append(f"report: {path}")
    lines.append(f"FIXTURES {report['status']}")
    return "\n".join(lines)


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT,
                        help="repository root (default: this checkout)")
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT,
                        help=f"where to write the JSON report (default: {DEFAULT_REPORT}, "
                             "relative to the root)")
    parser.add_argument("--port", type=int, default=2002, help="LibreOffice socket port")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None,
         engine_factory: Callable[[Path, int], Engine] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    mapping = fixture_keys.load_mapping(root)
    cases, orphans = load_cases(root)
    if not cases:
        print("fixtures: FAIL: no fixture under tests/fixtures")
        return 2
    try:
        engine = (engine_factory or LibreOfficeEngine)(root, args.port)
    except Exception as error:  # LibreOffice, UNO or openpyxl missing is an environment fault
        print(f"fixtures: cannot start the engine: {type(error).__name__}: {error}")
        return 2
    try:
        results = [run_case(case, engine, mapping) for case in cases]
        version = engine.version()
    finally:
        engine.close()
    sha, dirty = git_state(root)
    context = {"commit": sha, "dirty": dirty,
               "engine": {"name": "LibreOffice, VBA compatibility mode (not Excel)",
                          "version": version},
               "tools": {"python": platform.python_version()}}
    generated = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    report = build_report(results, orphans, context, generated)
    path = args.report if args.report.is_absolute() else root / args.report
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8", newline="\n")
    print(render_summary(report, args.report))
    return 0 if report["status"] == "PASS" else 1


# ---------------------------------------------------------------------------
# The LibreOffice engine: the harness of tools/lo_regression.py, loaded lazily so that the
# comparison above runs, and is tested, without LibreOffice.
# ---------------------------------------------------------------------------

CLEAR_FLAGS = 1 | 2 | 4 | 16  # VALUE | DATETIME | STRING | FORMULA; formats stay
EXCEL_EPOCH = datetime.date(1899, 12, 30)
TABLE_LIMIT = 3000
FX_CLEAR_ROWS = 64


def serial(text: str) -> float:
    """The spreadsheet serial number of an ISO date."""
    return float((datetime.date.fromisoformat(text) - EXCEL_EPOCH).days)


def cell_value(value: object, encoding: str) -> object:
    """What an input cell holds: a serial for a date, a number for a number, else the text."""
    if value in ("", None):
        return None
    if encoding == "date":
        return serial(str(value))
    if encoding in ("number", "count") and isinstance(value, (int, float)):
        return float(value)
    return str(value)


class LibreOfficeEngine:
    """Drives the template in a headless LibreOffice, one fresh document per case."""

    def __init__(self, root: Path = ROOT, port: int = 2002) -> None:
        import lo_regression  # needs uno and openpyxl; only here

        # The checkout whose template, modules and reference parameters are used: the one whose
        # fixtures are run (--root), never the one that holds this script.
        self._root = root
        self._lo = lo_regression
        self._office, self._desktop = lo_regression.launch_office(port)

    def version(self) -> str:
        try:
            out = subprocess.run(["soffice", "--version"], capture_output=True, text=True,
                                 check=True).stdout.strip()
        except (OSError, subprocess.CalledProcessError):
            return "unknown"
        return out or "unknown"

    def close(self) -> None:
        self._lo.close_office(self._office, self._desktop)

    def run(self, inputs: fixture_keys.PrototypeInputs,
            mapping: fixture_keys.KeyTables) -> EngineRun:
        doc = self._lo.open_engine_document(self._desktop, self._root)
        try:
            self.check_parameters(doc)
            self.write_inputs(doc, inputs, mapping)
            line = self._lo.run_macro(doc, "RunEngine")
            return EngineRun(line, self.read_results(doc), self.read_transactions(doc))
        finally:
            doc.close(True)

    # --- reading the template -------------------------------------------------------------

    @staticmethod
    def origin(doc: Any, name: str) -> tuple[Any, int, int]:
        """(sheet, column, row) of a named cell, zero-based."""
        address = doc.NamedRanges.getByName(name).getReferredCells().getRangeAddress()
        return doc.Sheets.getByIndex(address.Sheet), address.StartColumn, address.StartRow

    def check_parameters(self, doc: Any) -> None:
        """The template's parameters, other than those a case sets, equal the reference's set."""
        path = self._root / PARAMETERS
        wanted = json.loads(path.read_text(encoding="utf-8"))["params"]
        for code, value in sorted(wanted.items()):
            if code in CASE_PARAMETERS:
                continue
            sheet, column, row = self.origin(doc, code)
            actual = sheet.getCellByPosition(column, row).Value
            if abs(actual - value) > 1e-12:
                raise EngineError(f"the template's parameter {code} is {actual!r}; the "
                                  f"reference's set has {value!r}")
        sheet, column, row = self.origin(doc, "Regime")
        if sheet.getCellByPosition(column, row).String != "CRR":
            raise EngineError("the template's Regime is not CRR")

    @staticmethod
    def check_headers(doc: Any, header: str, columns: Sequence[fixture_keys.InputKey]) -> None:
        """Every mapped column of an input sheet carries the header the mapping names."""
        sheet, first, row = LibreOfficeEngine.origin(doc, header)
        for key in columns:
            found = sheet.getCellByPosition(fixture_keys.column_index(key.column), row).String
            if found != key.header:
                raise EngineError(f"{key.sheet} column {key.column} is headed {found!r}, not "
                                  f"{key.header!r}: TEST_CASES.md and the template disagree")
        if first != fixture_keys.column_index(columns[0].column):
            raise EngineError(f"{header} is not in column {columns[0].column}")

    # --- writing the inputs ----------------------------------------------------------------

    def write_inputs(self, doc: Any, inputs: fixture_keys.PrototypeInputs,
                     mapping: fixture_keys.KeyTables) -> None:
        sheet, column, row = self.origin(doc, "AsOfDate")
        if sheet.isProtected():
            sheet.unprotect("")
        sheet.getCellByPosition(column, row).setValue(serial(inputs.params["AsOfDate"]))
        sheet, column, row = self.origin(doc, "ReportingCcy")
        sheet.getCellByPosition(column, row).setString(inputs.params["ReportingCcy"])
        self.write_rows(doc, "NettingSets", "NettingSets_Header", 200, inputs.netting_sets, mapping)
        self.write_rows(doc, "Transactions", "Transactions_Header", 5000, inputs.legs, mapping)
        self.write_fx(doc, inputs.fx)

    def write_rows(self, doc: Any, sheet_name: str, header: str, capacity: int,
                   rows: Sequence[Mapping[str, Any]], mapping: fixture_keys.KeyTables) -> None:
        columns = mapping.sheet_columns(sheet_name)
        self.check_headers(doc, header, columns)
        if len(rows) > capacity:
            raise EngineError(f"{len(rows)} rows do not fit on {sheet_name} ({capacity})")
        sheet, _, top = self.origin(doc, header)
        if sheet.isProtected():
            sheet.unprotect("")
        first = fixture_keys.column_index(columns[0].column)
        last = fixture_keys.column_index(columns[-1].column)
        sheet.getCellRangeByPosition(first, top + 1, last, top + capacity).clearContents(CLEAR_FLAGS)
        for offset, row in enumerate(rows, 1):
            for key in columns:
                value = cell_value(row.get(key.field), key.encoding)
                if value is None:
                    continue
                cell = sheet.getCellByPosition(fixture_keys.column_index(key.column), top + offset)
                if isinstance(value, float):
                    cell.setValue(value)
                else:
                    cell.setString(str(value))

    def write_fx(self, doc: Any, fx: Mapping[str, float]) -> None:
        sheet, column, top = self.origin(doc, "FX_Table")
        if sheet.isProtected():
            sheet.unprotect("")
        for offset in range(1, FX_CLEAR_ROWS):
            for target in (column, column + 2):
                sheet.getCellByPosition(target, top + offset).clearContents(CLEAR_FLAGS)
        for offset, (code, rate) in enumerate(fx.items(), 1):
            sheet.getCellByPosition(column, top + offset).setString(code)
            sheet.getCellByPosition(column + 2, top + offset).setValue(float(rate))

    # --- reading the outputs ---------------------------------------------------------------

    def read_table(self, doc: Any, header: str) -> list[dict[str, Any]]:
        """The rows of an output table, each as header text -> value, until the first blank row."""
        sheet, first, top = self.origin(doc, header)
        titles = sheet.getCellRangeByPosition(first, top, first + 40, top).getDataArray()[0]
        width = next((i for i, title in enumerate(titles) if title == ""), len(titles))
        data = sheet.getCellRangeByPosition(first, top + 1, first + width - 1,
                                            top + TABLE_LIMIT).getDataArray()
        rows = []
        for values in data:
            if values[0] == "":
                break
            rows.append(dict(zip(titles[:width], values, strict=True)))
        return rows

    def read_results(self, doc: Any) -> dict[str, dict[str, Any]]:
        results: dict[str, dict[str, Any]] = {}
        for row in self.read_table(doc, "Results_Header"):
            key = str(row["NettingSetID"])
            if key in results:
                raise EngineError(f"Results holds more than one row for {key}")
            results[key] = row
        return results

    def read_transactions(self, doc: Any) -> dict[tuple[str, str], dict[str, Any]]:
        found: dict[tuple[str, str], dict[str, Any]] = {}
        for row in self.read_table(doc, "Positions_Header"):
            if row["Kind"] != "TRANSACTION":
                continue
            key = (str(row["NettingSetID"]), str(row["Position"]))
            if key in found:
                raise EngineError(f"Positions holds more than one row for {key}")
            found[key] = row
        return found


if __name__ == "__main__":
    sys.exit(main())
