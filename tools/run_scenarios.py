#!/usr/bin/env python3
"""Run the function cases and the workbook scenarios of tests/scenarios/ against the engine.

Two files and a third check, one headless LibreOffice, the harness of tools/lo_regression.py:

- tests/scenarios/functions.json: calls of the eight SFT_* worksheet functions with VBA
  arguments (domain edges, Booleans, text, error values, empty arrays, overflow). Each case
  says whether the call returns a number, returns a worksheet error, and never raises.
- tests/scenarios/workbook.json: a fixture is loaded into the template, one step damages the
  inputs or the layout, the engine runs (M_Main.RunSFT_Silent), and Results, Positions and
  Checks are compared with what the design says: an input error is listed on Checks and
  withholds what it affects, a damaged layout stops the run, and only the cases that say so
  raise into the caller.

- every fixture of tests/fixtures/ run unchanged: the outputs of the engine reconcile with one
  another, whatever the expected values say (Positions with Results, E* and the own funds
  chain, the totals, and a netting set that is not VALID showing no figure at all, never 0).

After each of them, the shading rules of the input sheets (tools/input_rules.py, #372) are
evaluated on the rows in use and compared with Checks both ways: an ERROR a rule cites has its
cell shaded and, after a run that ended OK, a shaded cell has that ERROR. The template as built
is run once with its demo portfolio, which must end OK and shade only the leg it rejects.

A function case passes when the outcome and, for a number, the value within
max(1e-9, 1e-9 x |expected|) are those expected. Every expected value is derived by hand
from the documented formula, never from the engine. The report (default
test-results/scenario-run.json) is machine readable; the exit status is 0 only when every case
and scenario passes and no file is malformed. LibreOffice in VBA compatibility mode is not
Excel: this run is not Excel evidence, and no rule is validated by it.

Usage: python tools/run_scenarios.py [--report PATH]
Needs LibreOffice (soffice), its Python UNO bridge and openpyxl (the harness of lo_regression).
"""

from __future__ import annotations

import argparse
import datetime
import functools
import json
import math
import platform
import re
import sys
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol

import check_codes
import fixture_keys
import input_rules
import run_fixtures

ROOT = Path(__file__).resolve().parents[1]
FUNCTIONS = Path("tests/scenarios/functions.json")
WORKBOOK = Path("tests/scenarios/workbook.json")
LIFECYCLE = Path("tests/scenarios/lifecycle.json")
FIXTURES = Path("tests/fixtures")
PARAMETERS = Path("tests/derivations/prototype/demo-portfolio.json")
DEFAULT_REPORT = Path("test-results/scenario-run.json")
ERROR_CODES = {"#NUM!": 2036, "#VALUE!": 2015, "#REF!": 2023, "#DIV/0!": 2007, "#N/A": 2042}
TOLERANCE = {"absolute": 1e-9, "relative": 1e-9}
OPERATIONS = {"set", "set_name", "clear", "delete_sheet", "delete_name", "restore_names", "reload", "copy_to_bank",
              "hide_rows", "insert_rows", "load_bank", "clear_bank", "rebase_fx", "download_prices", "press"}
# What the status line of Results says (#373), by its first words; NONE when it is blank
RESULTS_STATUS = {"CURRENT": "Results current", "OUT OF DATE": "OUT OF DATE", "NONE": ""}
# The test seams of Download prices (#397): an answer of the ECB that stands in for the network, or a fault
PRICE_FAULTS = {"ecb-answer", "ecb-write", "ecb-edit", "ecb-edit-rate", "ecb-offline", "ecb-http", "ecb-timeout", "prices-unavailable"}
FX_RATE_HEADER = "Units of ccy per 1 unit of reporting ccy"
FX_RATE_FORMULA = "Rate formula"  # the rate cell as entered, read beside the FX table
RECON_SHEETS = {"netting": "Reconciliation", "transaction": "TransactionReconciliation"}
BANK_SHEETS = {"netting": "BankNettingSets", "transaction": "BankTransactions"}
BANK_FILES = Path("tests/bankfiles")
RECON_CLASSES = ("MATCH", "DIFFERENCE", "NOT APPLICABLE", "MISSING IN CALCULATOR", "NOT IN BANK FILE", "DUPLICATE",
                 "WITHHELD", "EXCLUDED", "INVALID INPUT")
SEVERITIES = {"ERROR", "WARNING", "INFO"}
CASE_ID = re.compile(r"^[A-Z]{2}-\d{2}$")
SCENARIO_ID = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")
FORBIDDEN_CALL = re.compile(r"[;\n\r:']")
# The shading rules of the input sheets (#372) by id: their sheet, column, message and kind do not depend on
# where the tables are
SHADING = {rule.id: rule for rule in input_rules.rules(input_rules.Geometry(*[input_rules.Rows(1, 1)] * 5))}
SCRATCH_COLUMN = 300  # the first column where a shading rule is evaluated, far right of every input table
TABLES = Path("tests/derivations/prototype/regulatory-tables.json")
NOTE = ("LibreOffice in VBA compatibility mode is not Excel evidence, and no rule is validated "
        "by these cases (docs/methodology/TEST_CASES.md, Reference classes).")


@dataclass(frozen=True)
class FunctionCase:
    id: str
    call: str
    expect: Mapping[str, Any]
    note: str


@dataclass(frozen=True)
class Scenario:
    id: str
    description: str
    base: str
    steps: tuple[Mapping[str, Any], ...]
    expect: Mapping[str, Any]
    operation: str = "run"  # the button pressed after the steps: run (Run SFT) or validate (Validate inputs)


BUTTONS = {"run": "RunEngine", "validate": "ValidateEngine", "clear": "ClearEngine"}  # the TEST_LO function of each
# button. A scenario's operation is one of them, or none: then nothing is pressed after the steps, and the line is
# that of the last press step, so that what an edit after a run leaves on the sheets can be read (#373).
FINAL_OPERATIONS = (*BUTTONS, "none")


@dataclass(frozen=True)
class Phase:
    """One run of a lifecycle: the steps before it, what it must show, and how it must compare."""

    steps: tuple[Mapping[str, Any], ...]
    expect: Mapping[str, Any]
    same_as: int | None
    matches_fresh: bool


@dataclass(frozen=True)
class Lifecycle:
    id: str
    description: str
    base: str
    phases: tuple[Phase, ...]


@dataclass
class ScenarioRun:
    """What the engine left in the workbook; None where the table could not be read."""

    line: str
    checks: list[dict[str, Any]] | None = None
    results: dict[str, dict[str, Any]] | None = None
    transactions: list[dict[str, Any]] | None = None
    positions: list[dict[str, Any]] | None = None
    legcalc: list[dict[str, Any]] | None = None
    recon: dict[str, list[dict[str, Any]] | None] = field(default_factory=dict)  # "netting" / "transaction"
    recon_info: dict[str, str] = field(default_factory=dict)  # the summary line of each reconciliation sheet
    summary: dict[str, dict[str, Any]] = field(default_factory=dict)  # what ReconSummary shows for each sheet
    dashboard: dict[str, Any] | None = None  # what Home and the Dashboard show; None when unread
    loads: list[dict[str, Any]] = field(default_factory=list)  # each bank, rebase or download step: its line and Checks
    bank: dict[str, list[dict[str, Any]] | None] = field(default_factory=dict)  # the bank tables after the run
    fx: list[dict[str, Any]] | None = None  # the FX table of Params after the run
    print_header: str | None = None  # the header of a printed page after the run (#402); None when unread
    # (rule, sheet row) of each input cell shaded (#372); None when the shading could not be evaluated
    shaded: list[tuple[str, int]] | None = field(default_factory=list)
    results_status: str | None = None  # the status line of Results after the run (#373); None when unread


@dataclass
class Outcome:
    id: str
    kind: str
    failures: list[str] = field(default_factory=list)
    detail: str = ""

    @property
    def passed(self) -> bool:
        return not self.failures


class Engine(Protocol):
    """The workbook engine as the runner needs it; tests supply a fake."""

    def version(self) -> str: ...

    def run_functions(self, cases: Sequence[FunctionCase]) -> str: ...

    def run_scenario(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                     steps: Sequence[Mapping[str, Any]], operation: str = "run") -> ScenarioRun: ...

    def run_lifecycle(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                      phases: Sequence[Phase]) -> tuple[list[ScenarioRun], dict[int, ScenarioRun]]: ...

    def run_template(self) -> ScenarioRun: ...

    def close(self) -> None: ...


# ---------------------------------------------------------------------------
# The files
# ---------------------------------------------------------------------------

def read_json(path: Path, kind: str) -> dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or data.get("schema_version") != 1 or data.get("kind") != kind:
        raise ValueError(f"{path.name}: expected schema_version 1 and kind {kind!r}")
    return data


def number_ok(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def load_function_cases(root: Path) -> tuple[list[FunctionCase], list[str]]:
    problems: list[str] = []
    cases: list[FunctionCase] = []
    seen: set[str] = set()
    data = read_json(root / FUNCTIONS, "sft-function-cases")
    for raw in data.get("cases", []):
        case_id = str(raw.get("id"))
        expect = raw.get("expect")
        if not CASE_ID.match(case_id) or case_id in seen:
            problems.append(f"{case_id}: the id is malformed or repeated")
        seen.add(case_id)
        call = str(raw.get("call", ""))
        if not call.startswith("SFT_") or FORBIDDEN_CALL.search(call):
            problems.append(f"{case_id}: the call must be one SFT_* expression")
        if not isinstance(expect, dict) or len(expect) != 1:
            problems.append(f"{case_id}: expect must hold exactly one of number or error")
            continue
        if "number" in expect and not number_ok(expect["number"]):
            problems.append(f"{case_id}: the expected number is not finite")
        if "error" in expect and expect["error"] not in ERROR_CODES:
            problems.append(f"{case_id}: unknown worksheet error {expect['error']!r}")
        if set(expect) - {"number", "error"}:
            problems.append(f"{case_id}: unknown expectation {sorted(set(expect))}")
        cases.append(FunctionCase(case_id, call, expect, str(raw.get("note", ""))))
    if not cases:
        problems.append("functions.json holds no case")
    return cases, problems


def check_step(scenario_id: str, step: Mapping[str, Any], root: Path = ROOT) -> list[str]:
    op = step.get("op")
    if op not in OPERATIONS:
        return [f"{scenario_id}: unknown step {op!r}"]
    needs = {"set": ("table", "column", "row", "value"), "set_name": ("name", "value"), "reload": (), "restore_names": (),
             "clear": ("table", "first_column", "last_column", "first_row", "last_row"),
             "delete_sheet": ("sheet",), "delete_name": ("name",), "copy_to_bank": (),
             "hide_rows": ("table", "first_row", "last_row"), "insert_rows": ("table", "row", "count"),
             "load_bank": ("sheet", "file"),
             "clear_bank": ("sheet",), "rebase_fx": (), "download_prices": (), "press": ("button",)}[op]
    found = [f"{scenario_id}: step {op} lacks {key!r}" for key in needs if key not in step]
    if op in ("load_bank", "clear_bank") and step.get("sheet") not in BANK_SHEETS.values():
        found.append(f"{scenario_id}: step {op} names {step.get('sheet')!r}, not a bank sheet")
    if op == "download_prices" and step.get("fault", "ecb-answer" if "ecb_answer" in step else None) not in \
            PRICE_FAULTS | {None}:
        found.append(f"{scenario_id}: step download_prices names the fault {step.get('fault')!r}")
    if op == "press" and step.get("button") not in BUTTONS:
        found.append(f"{scenario_id}: step press names {step.get('button')!r}, not one of {', '.join(BUTTONS)}")
    if op == "load_bank" and not (root / BANK_FILES / str(step.get("file", ""))).is_file():
        found.append(f"{scenario_id}: bank file {step.get('file')!r} is not in {BANK_FILES}")
    return found


def expect_problems(sid: str, expect: Mapping[str, Any]) -> list[str]:
    """What is malformed in the expectations of a scenario, beyond its line."""
    problems: list[str] = []
    wanted = list(expect.get("checks", [])) + list(expect.get("checks_absent", []))
    wanted += [check for load in expect.get("loads", []) for check in load.get("checks", [])]
    for item in wanted:
        if item.get("severity") not in SEVERITIES or not (item.get("contains") or item.get("code")):
            problems.append(f"{sid}: a check needs a severity and a text or a code")
        elif "code" in item and check_codes_listed().get(item["code"]) != item["severity"]:
            problems.append(f"{sid}: code {item['code']!r} is not listed as {item['severity']} in "
                            f"{check_codes.CATALOGUE}")
    for item in expect.get("shaded", []):
        if not isinstance(item, dict) or item.get("rule") not in SHADING or not isinstance(item.get("row"), int):
            problems.append(f"{sid}: a shaded cell needs a rule of tools/input_rules.py and a sheet row")
    for item in expect.get("shading_exempt", []):
        if not isinstance(item, dict) or item.get("rule") not in SHADING or not isinstance(item.get("row"), int) \
                or not item.get("reason"):
            problems.append(f"{sid}: a cell exempt from the shading check needs a rule, a sheet row and a reason")
    if "results_status" in expect and expect["results_status"] not in RESULTS_STATUS:
        problems.append(f"{sid}: results_status must be one of {', '.join(RESULTS_STATUS)}")
    if "print_header" in expect:
        try:
            re.compile(str(expect["print_header"]))
        except re.error:
            problems.append(f"{sid}: print_header must be a regular expression")
    for sheet, columns in expect.get("text_ids", {}).items():
        if sheet not in TEXT_ID_SHEETS or not isinstance(columns, dict) \
                or not all(isinstance(ids, list) and ids for ids in columns.values()):
            problems.append(f"{sid}: text_ids names an output sheet of {', '.join(TEXT_ID_SHEETS)} and, for each "
                            f"column, a list of IDs")
    return problems


def load_scenarios(root: Path) -> tuple[list[Scenario], list[str]]:
    problems: list[str] = []
    scenarios: list[Scenario] = []
    seen: set[str] = set()
    data = read_json(root / WORKBOOK, "sft-workbook-scenarios")
    for raw in data.get("scenarios", []):
        sid = str(raw.get("id"))
        if not SCENARIO_ID.match(sid) or sid in seen:
            problems.append(f"{sid}: the id is malformed or repeated")
        seen.add(sid)
        base = str(raw.get("base"))
        if not (root / FIXTURES / f"{base}.json").is_file():
            problems.append(f"{sid}: base fixture {base!r} does not exist")
        steps = tuple(raw.get("steps", []))
        for step in steps:
            problems += check_step(sid, step, root)
        expect = raw.get("expect")
        if not isinstance(expect, dict) or "line" not in expect:
            problems.append(f"{sid}: expect must hold a line")
            continue
        problems += expect_problems(sid, expect)
        operation = str(raw.get("operation", "run"))
        if operation not in FINAL_OPERATIONS:
            problems.append(f"{sid}: operation must be one of {', '.join(FINAL_OPERATIONS)}")
            continue
        scenarios.append(Scenario(sid, str(raw.get("description", "")), base, steps, expect, operation))
    if not scenarios:
        problems.append("workbook.json holds no scenario")
    return scenarios, problems


# ---------------------------------------------------------------------------
# Function cases
# ---------------------------------------------------------------------------

def load_lifecycles(root: Path) -> tuple[list[Lifecycle], list[str]]:
    problems: list[str] = []
    found: list[Lifecycle] = []
    seen: set[str] = set()
    data = read_json(root / LIFECYCLE, "sft-lifecycle-scenarios")
    for raw in data.get("scenarios", []):
        sid = str(raw.get("id"))
        if not SCENARIO_ID.match(sid) or sid in seen:
            problems.append(f"{sid}: the id is malformed or repeated")
        seen.add(sid)
        base = str(raw.get("base"))
        if not (root / FIXTURES / f"{base}.json").is_file():
            problems.append(f"{sid}: base fixture {base!r} does not exist")
        phases = []
        for number, item in enumerate(raw.get("phases", []), 1):
            steps = tuple(item.get("steps", []))
            for step in steps:
                problems += check_step(sid, step, root)
            expect = item.get("expect")
            if not isinstance(expect, dict) or "line" not in expect:
                problems.append(f"{sid}: phase {number} must expect a line")
                continue
            same_as = item.get("same_as")
            if same_as is not None and not (isinstance(same_as, int) and 1 <= same_as < number):
                problems.append(f"{sid}: phase {number} compares with a phase that does not come before it")
            phases.append(Phase(steps, expect, same_as, bool(item.get("matches_fresh", False))))
        if len(phases) < 2:
            problems.append(f"{sid}: a lifecycle has at least two phases")
        found.append(Lifecycle(sid, str(raw.get("description", "")), base, tuple(phases)))
    if not found:
        problems.append("lifecycle.json holds no scenario")
    return found, problems


def function_macro(cases: Sequence[FunctionCase]) -> str:
    """Basic module that makes each call with errors trapped and reports id=KIND value;."""
    lines = ["Option Explicit", "Public Function RunFunctionCases() As String",
             "    Dim v As Variant", "    Dim out As String"]
    for case in cases:
        lines += ["    v = Empty", "    Err.Clear", "    On Error Resume Next",
                  f"    v = {case.call}",
                  "    If Err.Number <> 0 Then",
                  f'        out = out & "{case.id}=RAISED " & Err.Number & ";"',
                  "    ElseIf IsError(v) Then",
                  f'        out = out & "{case.id}=ERROR " & CLng(v) & ";"',
                  "    ElseIf VarType(v) = 8 Or VarType(v) = 11 Or IsEmpty(v) Then",
                  f'        out = out & "{case.id}=OTHER ;"',
                  "    Else",
                  f'        out = out & "{case.id}=NUMBER " & Trim(Str(v)) & ";"',
                  "    End If", "    On Error GoTo 0"]
    return "\n".join(lines + ["    RunFunctionCases = out", "End Function"]) + "\n"


def parse_function_output(text: str) -> dict[str, tuple[str, str]]:
    found: dict[str, tuple[str, str]] = {}
    for part in text.split(";"):
        if "=" not in part:
            continue
        case_id, _, rest = part.partition("=")
        kind, _, value = rest.partition(" ")
        found[case_id.strip()] = (kind, value.strip())
    return found


def evaluate_function(case: FunctionCase, outcome: tuple[str, str] | None) -> Outcome:
    result = Outcome(case.id, "function", detail=f"{case.call}: {case.note}")
    if outcome is None:
        result.failures.append("no result: the case did not run")
        return result
    kind, value = outcome
    if kind == "RAISED":
        result.failures.append(f"raised error {value}; a call must return, never raise")
    elif "error" in case.expect:
        want = ERROR_CODES[case.expect["error"]]
        if kind != "ERROR" or value != str(want):
            result.failures.append(f"expected {case.expect['error']}, got {kind} {value}")
    elif kind != "NUMBER":
        result.failures.append(f"expected a number, got {kind} {value}".strip())
    else:
        expected = float(case.expect["number"])
        try:
            actual = float(value)
        except ValueError:
            result.failures.append(f"the result {value!r} is not a number")
            return result
        bound = max(TOLERANCE["absolute"], TOLERANCE["relative"] * abs(expected))
        if not math.isfinite(actual) or abs(actual - expected) > bound:
            result.failures.append(f"expected {expected!r}, got {actual!r} (bound {bound:g})")
    return result


# ---------------------------------------------------------------------------
# Workbook scenarios
# ---------------------------------------------------------------------------

def first_word(line: str) -> str:
    return line.split("|")[0].strip()


def matches(row: Mapping[str, Any], want: Mapping[str, Any]) -> bool:
    """A Checks line with the severity, the text, and the sheet, code and field a check gives (#373)."""
    return (row.get("Severity") == want["severity"] and want.get("contains", "") in str(row.get("Message", ""))
            and all(key not in want or row.get(column) == want[key]
                    for key, column in (("sheet", "Sheet"), ("code", "Code"), ("field", "Field"))))


def described(want: Mapping[str, Any]) -> str:
    """A check as a failure names it."""
    parts = [want["severity"]] + [f"{key} {want[key]!r}" for key in ("code", "field", "sheet") if key in want]
    return " ".join(parts) + (f" containing {want['contains']!r}" if want.get("contains") else "")


@functools.cache
def check_codes_listed() -> dict[str, str]:
    """The codes of docs/CHECK_CODES.md and their severity (#373)."""
    return check_codes.read_catalogue(ROOT)[0]


def code_failures(rows: Sequence[Mapping[str, Any]] | None, where: str = "") -> list[str]:
    """Every Checks line names a listed code with its listed severity, and its origin (#373)."""
    found: list[str] = []
    listed = check_codes_listed()
    for number, row in enumerate(rows or [], 1):
        code, severity = row.get("Code"), row.get("Severity")
        line = f"{where}Checks line {number} ({severity} {str(row.get('Message', ''))[:60]!r})"
        if code not in listed:
            found.append(f"{line} has code {code!r}, not one of {check_codes.CATALOGUE}")
        elif listed[code] != severity:
            found.append(f"{line} has code {code}, listed as {listed[code]}")
        if not row.get("Origin"):
            found.append(f"{line} names no origin")
    return found


def results_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """What Results must show: statuses, E* where given, and no row at all when the run must leave none."""
    found: list[str] = []
    for ns, status in expect.get("statuses", {}).items():
        row = (run.results or {}).get(ns)
        if row is None:
            found.append(f"{ns}: no row on Results")
        elif row.get("Status") != status:
            found.append(f"{ns}: status {row.get('Status')!r}, expected {status!r}")
    # An E* (EAD) given for a netting set, to a relative 1e-9: a rebase of the FX table (#397) changes the
    # reporting currency, not the exposure
    for ns, want in expect.get("exposures", {}).items():
        row = (run.results or {}).get(ns)
        got = None if row is None else row.get("E* (EAD)")
        if not isinstance(got, float) or not math.isclose(got, float(want), rel_tol=1e-9):
            found.append(f"{ns}: E* (EAD) {got!r}, expected {want!r}")
    # What a run records of the FX rates (#397): the source in the result line, and rates of the FX table
    if "fx_source" in expect and f" | FX {expect['fx_source']}" not in run.line:
        found.append(f"the result line {run.line!r} does not record FX {expect['fx_source']!r}")
    rates = {str(row.get("Currency Code")): row.get(FX_RATE_HEADER) for row in run.fx or []}
    for code, want in expect.get("fx_rates", {}).items():
        got = rates.get(code)
        if not isinstance(got, float) or not math.isclose(got, float(want), rel_tol=1e-9):
            found.append(f"the FX rate of {code} is {got!r}, expected {want!r}")
    formulas = {str(row.get("Currency Code")): row.get(FX_RATE_FORMULA) for row in run.fx or []}
    for code, want in expect.get("fx_formulas", {}).items():
        if formulas.get(code) != want:
            found.append(f"the FX rate of {code} is entered as {formulas.get(code)!r}, expected {want!r}")
    # An absence is only shown on a table that could be read: an unreadable one fails the
    # expectation, unless the scenario removes the table on purpose and says so.
    if expect.get("results_empty"):
        if run.results is None:
            found.append("Results could not be read; it cannot be shown empty")
        elif run.results:
            found.append(f"Results holds {len(run.results)} row(s); the run must leave none")
    return found


def checks_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """What Checks must list, must not list, and whether it must be unreadable."""
    found: list[str] = []
    if expect.get("checks_unreadable") and run.checks is not None:
        found.append("Checks was readable; the case expects it to be missing")
    for want in expect.get("checks", []):
        if not any(matches(row, want) for row in run.checks or []):
            found.append(f"Checks lacks {described(want)}")
    for want in expect.get("checks_absent", []):
        if run.checks is None:
            found.append(f"Checks could not be read; it cannot be shown free of {described(want)}")
        elif any(matches(row, want) for row in run.checks):
            found.append(f"Checks holds {described(want)}")
    return found + code_failures(run.checks)


def load_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """What each load_bank, clear_bank, rebase_fx or download_prices step returned, in order: the start of
    its result line, and what Checks listed right after it (a run rewrites Checks)."""
    found: list[str] = []
    wanted = expect.get("loads", [])
    if len(run.loads) != len(wanted):
        found.append(f"{len(run.loads)} bank file step(s) ran, the case lists {len(wanted)}")
    for number, (want, got) in enumerate(zip(wanted, run.loads, strict=False), 1):
        if not str(got.get("line", "")).startswith(want["line"]):
            found.append(f"bank step {number} returned {got.get('line')!r}, expected {want['line']!r}...")
        for check in want.get("checks", []):
            if not any(matches(row, check) for row in got.get("checks") or []):
                found.append(f"bank step {number}: Checks lacks {described(check)}")
        found += code_failures(got.get("checks"), f"bank step {number}: ")
    return found


def bank_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The rows each bank sheet must hold after the steps.

    A list gives every row, in order. A mapping gives the number of rows under "count" and some of them by
    their number from 1, for a table too long to list.
    """
    found: list[str] = []
    for key, rows in expect.get("bank", {}).items():
        table = run.bank.get(key)
        if table is None:
            found.append(f"{BANK_SHEETS[key]} could not be read")
            continue
        if isinstance(rows, Mapping):
            count = rows["count"]
            listed = {int(number): want for number, want in rows.items() if number != "count"}
        else:
            count = len(rows)
            listed = dict(enumerate(rows, 1))
        if len(table) != count:
            found.append(f"{BANK_SHEETS[key]} holds {len(table)} row(s), expected {count}")
        for number, want in sorted(listed.items()):
            got = table[number - 1] if number <= len(table) else {}
            for column, value in want.items():
                if got.get(column) != value:
                    found.append(f"{BANK_SHEETS[key]} row {number}: {column} is {got.get(column)!r}, expected {value!r}")
    return found


def positions_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """How many transaction rows Positions must hold for each netting set."""
    found: list[str] = []
    for ns, count in expect.get("transaction_rows", {}).items():
        if run.transactions is None:
            found.append(f"Positions could not be read; the rows of {ns} cannot be counted")
            continue
        rows = sum(1 for row in run.transactions if row.get("NettingSetID") == ns)
        if rows != count:
            found.append(f"{ns}: {rows} transaction row(s) on Positions, expected {count}")
    return found


def recon_matches(row: Mapping[str, Any], want: Mapping[str, Any]) -> bool:
    """A row of a reconciliation sheet as an expectation describes it: its ID, figure, result and note."""
    ident = row.get("NettingSetID" if want["sheet"] == "netting" else "TransactionID")
    return (row.get("Result") == want["result"] and ("id" not in want or ident == want["id"])
            and ("measure" not in want or row.get("Figure") == want["measure"])
            and ("note" not in want or want["note"] in str(row.get("Note", ""))))


def recon_row_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The rows each reconciliation sheet must hold, and the count of each class."""
    found: list[str] = []
    for want in expect.get("recon", []):
        rows = run.recon.get(want["sheet"])
        if rows is None:
            found.append(f"{RECON_SHEETS[want['sheet']]} could not be read")
            continue
        count = sum(1 for row in rows if recon_matches(row, want))
        if count != want.get("count", 1):
            found.append(f"{RECON_SHEETS[want['sheet']]}: {count} row(s) {want.get('id', '')} "
                         f"{want.get('measure', '')} {want['result']}, expected {want.get('count', 1)}")
    for sheet, classes in expect.get("recon_counts", {}).items():
        rows = run.recon.get(sheet)
        for cls, count in classes.items():
            actual = None if rows is None else sum(1 for row in rows if row.get("Result") == cls)
            if actual != count:
                found.append(f"{RECON_SHEETS[sheet]}: {actual} {cls} row(s), expected {count}")
    for sheet, classes in expect.get("recon_only", {}).items():
        rows = run.recon.get(sheet)
        if not rows:
            found.append(f"{RECON_SHEETS[sheet]} holds no row; expected rows of {classes}")
            continue
        others = sorted({str(row.get("Result")) for row in rows} - set(classes))
        if others:
            found.append(f"{RECON_SHEETS[sheet]} holds {others}; expected only {classes}")
    return found


def summary_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The line above each reconciliation table and the figures of ReconSummary."""
    found: list[str] = []
    for sheet, text in expect.get("recon_info", {}).items():
        if text not in run.recon_info.get(sheet, ""):
            found.append(f"the summary line of {RECON_SHEETS[sheet]} is {run.recon_info.get(sheet)!r}; "
                         f"expected it to contain {text!r}")
    for sheet, want in expect.get("summary", {}).items():
        shown = run.summary.get(sheet, {})
        for cls, count in want.get("counts", {}).items():
            if shown.get("counts", {}).get(cls) != count:
                found.append(f"ReconSummary, {sheet}: {shown.get('counts', {}).get(cls)!r} {cls}, expected {count}")
        for key in ("difference_sum", "difference_max"):
            if key in want and not agree(shown.get(key), float(want[key])):
                found.append(f"ReconSummary, {sheet}: {key} {shown.get(key)!r}, expected {want[key]}")
        if "largest" in want and shown.get("largest") != want["largest"]:
            found.append(f"ReconSummary, {sheet}: largest differences {shown.get('largest')!r}, "
                         f"expected {want['largest']!r}")
    return found


TEXT_ID_SHEETS = ("Results", "Positions", "LegCalc", "Checks")  # the output sheets text_ids may name


def text_id_rows(run: ScenarioRun, sheet: str) -> list[dict[str, Any]] | None:
    """The rows of an output sheet as read after the run; None when it could not be read."""
    if sheet == "Results":
        return None if run.results is None else list(run.results.values())
    return {"Positions": run.positions, "LegCalc": run.legcalc, "Checks": run.checks}[sheet]


def text_id_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """Each ID text_ids names must stand, as the same text, in its column of the output sheet (#413): a
    cell that turned 00123 into the number 123 is read back as a number and does not count."""
    found: list[str] = []
    for sheet, columns in expect.get("text_ids", {}).items():
        rows = text_id_rows(run, sheet)
        if rows is None:
            found.append(f"{sheet} could not be read; its IDs cannot be checked")
            continue
        for column, ids in columns.items():
            texts = {row.get(column) for row in rows if isinstance(row.get(column), str)}
            found += [f"{sheet}: {ident!r} is not text in the column {column!r}" for ident in ids
                      if ident not in texts]
    return found


def header_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The header a printed page would carry after the run (M_Main.PrintHeaderText, #402): the whole text
    must match the case's regular expression."""
    if "print_header" not in expect:
        return []
    if run.print_header is None:
        return ["the header of a printed page could not be read"]
    if not re.fullmatch(str(expect["print_header"]), run.print_header):
        return [f"the printed header is {run.print_header!r}, expected {expect['print_header']!r}"]
    return []


def shading_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The shading of the input sheets (#372) against Checks, and against the case's list when it gives one.

    Every ERROR whose message is the one a shading rule cites must have its cell shaded. After a
    completed run (OK), which read every input, every shaded cell must also have that ERROR on its
    row, or for a repeated ID anywhere on its sheet: the shading marks no value the engine accepts.
    """
    if run.shaded is None:
        complete = first_word(run.line) == "OK" and run.checks is not None
        return ["the shading of the input sheets could not be evaluated"] if complete or "shaded" in expect else []
    found: list[str] = []
    shaded = set(run.shaded)
    exempt = {(str(item["rule"]), int(item["row"])) for item in expect.get("shading_exempt", [])}
    errors = [(str(row.get("Sheet")), num(row.get("Row")), str(row.get("Message", "")))
              for row in run.checks or [] if row.get("Severity") == "ERROR"]
    for sheet, row, message in errors:
        for rule in SHADING.values():
            if rule.sheet == sheet and rule.message in message and row is not None \
                    and (rule.id, int(row)) not in shaded | exempt:
                found.append(f"{sheet}!{rule.column}{int(row)} is not shaded by {rule.id}, but Checks says {message!r}")
    if first_word(run.line) == "OK" and run.checks is not None:
        for rule_id, row in sorted(shaded - exempt):
            rule = SHADING[rule_id]
            if not any(sheet == rule.sheet and rule.message in message and (rule.duplicate or found_row == row)
                       for sheet, found_row, message in errors):
                found.append(f"{rule.sheet}!{rule.column}{row} is shaded by {rule_id}, but Checks has no ERROR "
                             f"{rule.message!r} there")
    if "shaded" in expect:
        wanted = {(str(item["rule"]), int(item["row"])) for item in expect["shaded"]}
        if shaded != wanted:
            found.append(f"shaded {sorted(shaded)}, expected {sorted(wanted)}")
    return found


def status_failures(expect: Mapping[str, Any], run: ScenarioRun) -> list[str]:
    """The status line of Results against the state expected: CURRENT, OUT OF DATE or NONE (#373)."""
    if "results_status" not in expect:
        return []
    shown = run.results_status
    state = None if shown is None else next(
        (key for key, words in RESULTS_STATUS.items() if words and shown.startswith(words)), "NONE" if not shown else None)
    if state != expect["results_status"]:
        return [f"Results says {shown!r}, expected {expect['results_status']}"]
    return []


def evaluate_scenario(scenario: Scenario, run: ScenarioRun) -> Outcome:
    outcome = Outcome(scenario.id, "scenario", detail=scenario.description)
    expect = scenario.expect
    if first_word(run.line) != expect["line"]:
        outcome.failures.append(f"the run ended {first_word(run.line)!r}, expected {expect['line']!r}")
    for part in (results_failures, checks_failures, positions_failures, recon_row_failures,
                 summary_failures, load_failures, bank_failures, header_failures, shading_failures,
                 text_id_failures):
        outcome.failures += part(expect, run)
    outcome.failures += status_failures(expect, run)
    if expect.get("dashboard"):
        outcome.failures += dashboard_findings(run)
        if expect["dashboard"] is not True and (run.dashboard or {}).get("state") != expect["dashboard"]:
            outcome.failures.append(f"the Dashboard says {(run.dashboard or {}).get('state')!r}, "
                                    f"expected {expect['dashboard']!r}")
    return outcome


# ---------------------------------------------------------------------------
# Reconciliation: what the engine wrote on Results and Positions must agree with itself
# ---------------------------------------------------------------------------

AMOUNT_TOLERANCE = {"absolute": 1e-6, "relative": 1e-9}
FIGURES = ("E* (EAD)", "Risk weight (illustrative)", "RWA (illustrative)",
           "Own funds requirement (illustrative)")
# What Results may show for a netting set that is not VALID: who it is and why, never a figure.
IDENTITY_COLUMNS = frozenset({"NettingSetID", "Counterparty", "Regime", "MNA", "Exposure class", "Status"})
TOTAL_STATUS = re.compile(r"^(\d+) of (\d+) netting set\(s\) VALID; (\d+) withheld$")


def num(value: object) -> float | None:
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        return None
    return float(value)


def agree(left: object, right: float) -> bool:
    value = num(left)
    bound = max(AMOUNT_TOLERANCE["absolute"], AMOUNT_TOLERANCE["relative"] * abs(right))
    return value is not None and abs(value - right) <= bound


def column_sum(rows: Sequence[Mapping[str, Any]], key: str) -> float:
    return sum(num(row.get(key)) or 0.0 for row in rows)


def netted_findings(ns: str, row: Mapping[str, Any], rows: Sequence[Mapping[str, Any]]) -> list[str]:
    """A netting set under a master netting agreement: currency and issue rows give its sums."""
    found: list[str] = []
    currencies = [r for r in rows if r.get("Kind") == "CURRENCY"]
    issues = [r for r in rows if r.get("Kind") == "ISSUE"]
    sum_e, sum_c = column_sum(currencies, "Lent / posted (E)"), column_sum(currencies, "Received / held (C)")
    net = abs(column_sum(issues, "E_s x H_s"))
    gross = column_sum(issues, "|E_s| x H_s")
    count = sum(1 for r in issues if r.get("Counted in N / currency role") == "Y")
    fx_term = column_sum(currencies, "FX term")
    idiosyncratic = 0.6 * gross / math.sqrt(count) if count else 0.0
    for label, key, value in (("Sum E", "Sum E (lent)", sum_e), ("Sum C", "Sum C (received)", sum_c),
                              ("net exposure", "Net exposure", net), ("gross exposure", "Gross exposure", gross),
                              ("N", "N (issues)", float(count)), ("0.4 x net", "0.4 x net", 0.4 * net),
                              ("idiosyncratic term", "0.6 x gross / sqrt(N)", idiosyncratic),
                              ("FX term", "FX term", fx_term)):
        if not agree(row.get(key), value):
            found.append(f"{ns}: {label} on Results is {row.get(key)!r}, Positions gives {value!r}")
    e_star = max(0.0, sum_e - sum_c + 0.4 * net + idiosyncratic + fx_term)
    if not agree(row.get("E* (EAD)"), e_star):
        found.append(f"{ns}: E* on Results is {row.get('E* (EAD)')!r}, its terms give {e_star!r}")
    return found


def single_findings(ns: str, row: Mapping[str, Any], rows: Sequence[Mapping[str, Any]]) -> list[str]:
    """A netting set without netting: one Positions row per transaction, summed on Results."""
    found: list[str] = []
    transactions = [r for r in rows if r.get("Kind") == "TRANSACTION"]
    for label, key, source in (("Sum E", "Sum E (lent)", "Lent / posted (E)"),
                               ("Sum C", "Sum C (received)", "Received / held (C)"),
                               ("FX term", "FX term", "FX term"), ("E*", "E* (EAD)", "E* (transaction)")):
        total = column_sum(transactions, source)
        if not agree(row.get(key), total):
            found.append(f"{ns}: {label} on Results is {row.get(key)!r}, the transactions give {total!r}")
    for r in transactions:
        e_star = max(0.0, (num(r.get("E x (1 + H)")) or 0.0) - (num(r.get("C x (1 - H - Hfx)")) or 0.0))
        if not agree(r.get("E* (transaction)"), e_star):
            found.append(f"{ns} {r.get('Position')}: E* {r.get('E* (transaction)')!r}, its terms give {e_star!r}")
    return found


def valid_findings(ns: str, row: Mapping[str, Any], rows: Sequence[Mapping[str, Any]],
                   capital_ratio: float) -> list[str]:
    figures = {key: num(row.get(key)) for key in FIGURES}
    found = [f"{ns}: VALID, but {key} is {row.get(key)!r}, not a number" for key, v in figures.items() if v is None]
    if found:
        return found
    e_star, weight, rwa = (figures[key] or 0.0 for key in FIGURES[:3])
    if e_star < 0:
        found.append(f"{ns}: E* is negative")
    if not agree(row.get("RWA (illustrative)"), e_star * weight):
        found.append(f"{ns}: RWA is not E* x the risk weight")
    if not agree(row.get("Own funds requirement (illustrative)"), rwa * capital_ratio):
        found.append(f"{ns}: the own funds requirement is not RWA x {capital_ratio}")
    return found + (netted_findings(ns, row, rows) if row.get("MNA") == "Y" else single_findings(ns, row, rows))


def withheld_findings(ns: str, row: Mapping[str, Any], rows: Sequence[Mapping[str, Any]]) -> list[str]:
    """A netting set that is not VALID shows no figure, which would read as 0, and no position."""
    found = [f"{ns}: {row.get('Status')!r} but {key} shows {value!r}"
             for key, value in row.items() if key not in IDENTITY_COLUMNS and value not in ("", None)]
    if rows:
        found.append(f"{ns}: {row.get('Status')!r} but Positions holds {len(rows)} row(s) for it")
    return found


def total_findings(results: Mapping[str, Mapping[str, Any]], sets: Mapping[str, Mapping[str, Any]]
                   ) -> list[str]:
    totals = [row for key, row in results.items() if key not in sets]
    if len(totals) != 1:
        return [f"Results holds {len(totals)} total row(s), expected 1"]
    row = totals[0]
    valid = [r for r in sets.values() if r.get("Status") == "VALID"]
    found = [f"total {key} is {row.get(key)!r}, the VALID netting sets give {column_sum(valid, key)!r}"
             for key in FIGURES[:1] + FIGURES[2:] if not agree(row.get(key), column_sum(valid, key))]
    match = TOTAL_STATUS.match(str(row.get("Status")))
    if match is None:
        found.append(f"the status of the total, {row.get('Status')!r}, is not in the form 'k of n netting set(s) VALID; m withheld'")
    elif (int(match[1]), int(match[2]), int(match[3])) != (len(valid), len(sets), len(sets) - len(valid)):
        found.append(f"the total says {match[1]} of {match[2]} VALID and {match[3]} withheld, Results has "
                     f"{len(valid)} of {len(sets)} and {len(sets) - len(valid)} withheld")
    return found


def reconcile(run: ScenarioRun, capital_ratio: float) -> list[str]:
    """Every disagreement of the engine's outputs with each other; empty when they reconcile."""
    if run.results is None or run.positions is None:
        return ["Results or Positions could not be read"]
    if not run.results:
        return [f"the run left {len(run.positions)} Positions row(s) and no Results row"] if run.positions else []
    sets = {key: row for key, row in run.results.items() if row.get("Status") is not None
            and not str(key).startswith("TOTAL")}
    found: list[str] = []
    orphans = sorted({str(r.get("NettingSetID")) for r in run.positions if r.get("NettingSetID") not in sets})
    found += [f"Positions holds rows for {name!r}, which has no netting-set row on Results" for name in orphans]
    for ns, row in sets.items():
        rows = [r for r in run.positions if r.get("NettingSetID") == ns]
        found += (valid_findings(ns, row, rows, capital_ratio) if row.get("Status") == "VALID"
                  else withheld_findings(ns, row, rows))
    found += total_findings(run.results, sets)
    headers = next(iter(run.results.values())).keys()
    found += [f"the header {name!r} of Results does not say that the figure is illustrative"
              for name in headers if name in ("Risk weight", "RWA", "Own funds requirement")]
    return found


def is_total_row(key: object, row: Mapping[str, Any]) -> bool:
    """A total row of Results, as CORE_Reconcile.IsTotalRow tells it: an ID starting "TOTAL " and no MNA
    flag, so that a netting set whose ID happens to start with TOTAL is still a netting set."""
    return str(key).startswith("TOTAL ") and row.get("MNA") in ("", None)


def dashboard_expected(run: ScenarioRun) -> dict[str, Any]:
    """What Home and the Dashboard must show, worked out from Results, Checks and the reconciliation rows."""
    sets = [row for key, row in (run.results or {}).items() if not is_total_row(key, row)]
    valid = [row for row in sets if row.get("Status") == "VALID"]

    def status(prefix: str) -> int:
        return sum(1 for row in sets if str(row.get("Status", "")).startswith(prefix))

    def split(column: str, code: str) -> list[float]:
        mine = [row for row in sets if row.get(column) == code]
        ok = [row for row in mine if row.get("Status") == "VALID"]
        return [len(ok), sum(num(row.get("E* (EAD)")) or 0.0 for row in ok),
                status_count(mine, "INVALID") + status_count(mine, "INCOMPLETE")]

    ranked = sorted(valid, key=lambda row: -(num(row.get("E* (EAD)")) or 0.0))[:10]
    severities = [str(row.get("Severity")) for row in run.checks or []]
    recon = {label: [sum(1 for row in run.recon.get(key) or [] if row.get("Result") == cls)
                     for cls in ("MATCH", "DIFFERENCE")] for label, key in (("Netting sets", "netting"),
                                                                            ("Transactions", "transaction"))}
    return {"state": "COMPLETED", "VALID": len(valid), "INCOMPLETE": status("INCOMPLETE"),
            "INVALID": status("INVALID"), "NO TRANSACTIONS": status("NO TRANSACTIONS"),
            "E*": sum(num(row.get("E* (EAD)")) or 0.0 for row in valid),
            "withheld": status("INVALID") + status("INCOMPLETE"),
            "regime": {code: split("Regime", code) for code in ("CRR", "BCBS")},
            "class": {code: split("Exposure class", code) for code in ("SOV", "INST", "CORP", "QCCP")},
            "top": [[row.get("NettingSetID"), num(row.get("E* (EAD)"))] for row in ranked],
            "checks": {severity: severities.count(severity) for severity in ("ERROR", "WARNING", "INFO")},
            "recon": recon}


def status_count(rows: Sequence[Mapping[str, Any]], prefix: str) -> int:
    return sum(1 for row in rows if str(row.get("Status", "")).startswith(prefix))


def dashboard_findings(run: ScenarioRun) -> list[str]:
    """Every figure of Home and the Dashboard that does not follow from Results, Checks and the
    reconciliation: after a completed run each must agree, after any other none may show."""
    shown = run.dashboard
    if shown is None:
        return ["Home or the Dashboard could not be read"]
    if not run.results and first_word(run.line) == "OK":
        return []  # a run that wrote nothing: nothing on the Dashboard to agree with
    if first_word(run.line) != "OK":
        found = [] if shown["state"] == shown["home_state"] != "COMPLETED" else [
            f"after a run that did not complete Home says {shown['home_state']!r} and the Dashboard "
            f"{shown['state']!r}"]
        return found + [f"the Dashboard shows {value!r} for {label} after a run that did not complete"
                        for label, value in shown["figures"].items() if value != ""]
    want = dashboard_expected(run)
    found = [f"Home says {shown['home_state']!r}, the Dashboard {shown['state']!r}; expected COMPLETED"
             for _ in [0] if (shown["state"], shown["home_state"]) != ("COMPLETED", "COMPLETED")]
    for key in ("VALID", "INCOMPLETE", "INVALID", "NO TRANSACTIONS", "withheld"):
        if shown.get(key) != want[key]:
            found.append(f"the Dashboard shows {shown.get(key)!r} {key} netting set(s); Results has {want[key]}")
    if not agree(shown.get("E*"), want["E*"]):
        found.append(f"the Dashboard shows E* {shown.get('E*')!r}; the VALID netting sets of Results sum to "
                     f"{want['E*']}")
    for block in ("regime", "class"):
        for code, (count, amount, withheld) in want[block].items():
            line = shown[block].get(code, [None, None, None])
            if line[0] != count or line[2] != withheld or not agree(line[1], amount):
                found.append(f"the Dashboard shows {line!r} for {block} {code}; Results gives "
                             f"{[count, amount, withheld]}")
    top = [[ident, value] for ident, value in shown["top"] if ident != ""]
    if [ident for ident, _ in top] != [ident for ident, _ in want["top"]] or not all(
            agree(value, float(other or 0.0)) for (_, value), (_, other) in zip(top, want["top"], strict=False)):
        found.append(f"the ten largest netting sets are {top!r}; Results gives {want['top']!r}")
    if shown["checks"] != want["checks"]:
        found.append(f"the Dashboard counts {shown['checks']!r} on Checks; Checks holds {want['checks']!r}")
    for label, (match, difference) in want["recon"].items():
        if shown["recon"].get(label, [None, None])[:2] != [match, difference]:
            found.append(f"the Dashboard shows {shown['recon'].get(label)!r} for the reconciliation of {label}; "
                         f"the sheet has MATCH {match}, DIFFERENCE {difference}")
    if f"VALID {want['VALID']}," not in str(shown["home_sets"]):
        found.append(f"Home says {shown['home_sets']!r}; Results has {want['VALID']} VALID netting set(s)")
    return found


def table_differences(left: ScenarioRun, right: ScenarioRun) -> list[str]:
    """The output tables in which two runs differ; the run summary, which carries a clock, is not one."""
    return [name for name, one, other in (("Results", left.results, right.results),
                                          ("Positions", left.positions, right.positions),
                                          ("LegCalc", left.legcalc, right.legcalc),
                                          ("Checks", left.checks, right.checks),
                                          ("Reconciliation", left.recon.get("netting"), right.recon.get("netting")),
                                          ("TransactionReconciliation", left.recon.get("transaction"),
                                           right.recon.get("transaction"))) if one != other]


def evaluate_lifecycle(life: Lifecycle, runs: Sequence[ScenarioRun],
                       fresh: Mapping[int, ScenarioRun]) -> list[str]:
    found: list[str] = []
    for number, (phase, run) in enumerate(zip(life.phases, runs, strict=True), 1):
        scenario = Scenario(life.id, life.description, life.base, phase.steps, phase.expect)
        found += [f"phase {number}: {text}" for text in evaluate_scenario(scenario, run).failures]
        if phase.same_as is not None:
            found += [f"phase {number}: {name} differs from phase {phase.same_as}"
                      for name in table_differences(run, runs[phase.same_as - 1])]
        if phase.matches_fresh:
            found += [f"phase {number}: {name} keeps what an earlier run left; a fresh run of the same inputs differs"
                      for name in table_differences(run, fresh[number])]
    return found


def build_report(outcomes: Sequence[Outcome], problems: Sequence[str], context: Mapping[str, Any],
                 generated: str) -> dict[str, Any]:
    ordered = sorted(outcomes, key=lambda o: (o.kind, o.id))
    failed = sum(1 for o in ordered if not o.passed)
    passed = bool(ordered) and failed == 0 and not problems
    return {"schema_version": 1, "kind": "sft-scenario-run", "status": "PASS" if passed else "FAIL",
            "commit": context["commit"], "dirty": context["dirty"], "engine": context["engine"],
            "tools": context["tools"], "note": NOTE, "problems": list(problems),
            "totals": {"cases": sum(1 for o in ordered if o.kind == "function"),
                       "scenarios": sum(1 for o in ordered if o.kind == "scenario"),
                       "reconciliations": sum(1 for o in ordered if o.kind == "reconciliation"),
                       "lifecycles": sum(1 for o in ordered if o.kind == "lifecycle"),
                       "failed": failed},
            "results": [{"id": o.id, "kind": o.kind, "status": "pass" if o.passed else "fail",
                         "failures": o.failures, "detail": o.detail} for o in ordered],
            "generated": generated}


def render_summary(report: Mapping[str, Any], path: Path | None) -> str:
    totals = report["totals"]
    lines = [f"scenarios: {totals['cases']} function case(s), {totals['scenarios']} workbook "
             f"scenario(s), {totals['lifecycles']} lifecycle(s), {totals['reconciliations']} reconciliation(s) against "
             f"{report['engine']['name']} {report['engine']['version']}"]
    lines += [f"  FAIL  {r['kind']} {r['id']}: {'; '.join(r['failures'])}" for r in report["results"]
              if r["status"] != "pass"]
    lines += [f"  FAIL  {problem}" for problem in report["problems"]]
    count = totals["cases"] + totals["scenarios"] + totals["lifecycles"] + totals["reconciliations"]
    lines.append(f"{count - totals['failed']} of {count} passed; no rule is validated by this run")
    if path is not None:
        lines.append(f"report: {path}")
    lines.append(f"SCENARIOS {report['status']}")
    return "\n".join(lines)


def scenario_failures(scenario: Scenario, run: ScenarioRun) -> list[str]:
    return evaluate_scenario(scenario, run).failures


def run_item(root: Path, engine: Engine, mapping: fixture_keys.KeyTables, base: str,
             steps: Sequence[Mapping[str, Any]], outcome: Outcome,
             judge: Callable[[ScenarioRun], list[str]], operation: str = "run") -> Outcome:
    """Load the base fixture, apply the steps, run the engine (or only validate the inputs) and let
    `judge` list what is wrong. Whatever goes wrong becomes the item's failure, never an exception: one
    must not stop the rest."""
    try:
        fixture = json.loads((root / FIXTURES / f"{base}.json").read_text(encoding="utf-8"))
        inputs = fixture_keys.prototype_inputs(fixture, mapping)
        outcome.failures += judge(engine.run_scenario(inputs, mapping, steps, operation))
    except Exception as error:
        outcome.failures.append(f"{type(error).__name__}: {error}")
    return outcome


def capital_ratio(root: Path) -> float:
    params = json.loads((root / PARAMETERS).read_text(encoding="utf-8"))["params"]
    return float(params["CapitalRatio"])


def run_lifecycle_item(root: Path, engine: Engine, mapping: fixture_keys.KeyTables,
                       life: Lifecycle) -> Outcome:
    outcome = Outcome(life.id, "lifecycle", detail=life.description)
    try:
        fixture = json.loads((root / FIXTURES / f"{life.base}.json").read_text(encoding="utf-8"))
        inputs = fixture_keys.prototype_inputs(fixture, mapping)
        runs, fresh = engine.run_lifecycle(inputs, mapping, life.phases)
        outcome.failures += evaluate_lifecycle(life, runs, fresh)
    except Exception as error:  # one lifecycle must not stop the rest
        outcome.failures.append(f"{type(error).__name__}: {error}")
    return outcome


def run_all(root: Path, engine: Engine, mapping: fixture_keys.KeyTables, cases: Sequence[FunctionCase],
            scenarios: Sequence[Scenario], lifecycles: Sequence[Lifecycle] = ()) -> list[Outcome]:
    outcomes: list[Outcome] = []
    parsed = parse_function_output(engine.run_functions(cases)) if cases else {}
    outcomes += [evaluate_function(case, parsed.get(case.id)) for case in cases]
    for scenario in scenarios:
        outcomes.append(run_item(root, engine, mapping, scenario.base, scenario.steps,
                                 Outcome(scenario.id, "scenario", detail=scenario.description),
                                 functools.partial(scenario_failures, scenario), scenario.operation))
    ratio = capital_ratio(root)
    outcomes += [run_lifecycle_item(root, engine, mapping, life) for life in lifecycles]
    for path in sorted((root / FIXTURES).glob("*.json")):
        outcomes.append(run_item(root, engine, mapping, path.stem, (),
                                 Outcome(path.stem, "reconciliation",
                                         detail="the outputs of the engine agree with one another"),
                                 lambda run: reconcile(run, ratio) + dashboard_findings(run)
                                 + shading_failures({}, run)))
    outcomes.append(template_outcome(engine))
    return outcomes


# The one input cell of the demo portfolio that is shaded: the asset type BOND of leg RJ2-L2 (netting set
# DEMO-REJECTED), a code the engine rejects on purpose, to show a rejected transaction
TEMPLATE_SHADED = [{"rule": "tx-asset", "row": 48}]


def template_outcome(engine: Engine) -> Outcome:
    """The template as built, with the demo portfolio: the run is OK and the only input cell shaded is the
    one the demo rejects on purpose (#372)."""
    outcome = Outcome("template-demo", "reconciliation",
                      detail="the demo portfolio of the template runs OK and shades only the leg it rejects")
    try:
        run = engine.run_template()
        if first_word(run.line) != "OK":
            outcome.failures.append(f"the run ended {first_word(run.line)!r}, expected 'OK'")
        outcome.failures += shading_failures({"shaded": TEMPLATE_SHADED}, run)
    except Exception as error:  # the item fails; it must not stop the report
        outcome.failures.append(f"{type(error).__name__}: {error}")
    return outcome


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT, help="repository root (default: this checkout)")
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT,
                        help="where to write the JSON report (default: test-results/scenario-run.json)")
    parser.add_argument("--port", type=int, default=2002, help="LibreOffice socket port")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None,
         engine_factory: Callable[[Path, int], Engine] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    mapping = fixture_keys.load_mapping(root)
    try:
        cases, problems = load_function_cases(root)
        scenarios, more = load_scenarios(root)
        lifecycles, lifecycle_problems = load_lifecycles(root)
    except (OSError, ValueError) as error:
        print(f"scenarios: FAIL: {error}")
        return 2
    problems += more + lifecycle_problems
    try:
        engine = (engine_factory or ScenarioEngine)(root, args.port)
    except Exception as error:  # LibreOffice, UNO or openpyxl missing is an environment fault
        print(f"scenarios: cannot start the engine: {type(error).__name__}: {error}")
        return 2
    try:
        outcomes = run_all(root, engine, mapping, cases, scenarios, lifecycles)
        version = engine.version()
    finally:
        engine.close()
    sha, dirty = run_fixtures.git_state(root)
    context = {"commit": sha, "dirty": dirty,
               "engine": {"name": "LibreOffice, VBA compatibility mode (not Excel)", "version": version},
               "tools": {"python": platform.python_version()}}
    generated = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    report = build_report(outcomes, problems, context, generated)
    path = args.report if args.report.is_absolute() else root / args.report
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8", newline="\n")
    print(render_summary(report, args.report))
    return 0 if report["status"] == "PASS" else 1


# ---------------------------------------------------------------------------
# The LibreOffice engine: the fixture runner's, with the damage steps and the function macro
# ---------------------------------------------------------------------------

class ScenarioEngine(run_fixtures.LibreOfficeEngine):
    """One fresh document per scenario, damaged by the steps after the inputs are written."""

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self.deleted: dict[str, tuple[str, Any, int]] = {}  # names a step deleted, for restore_names
        self.loads: list[dict[str, Any]] = []  # what the bank file and rebase steps returned since the last run
        self.pressed = ""  # the line of the last press step, for a scenario whose operation is none (#373)

    def run_functions(self, cases: Sequence[FunctionCase]) -> str:
        doc = self._lo.open_engine_document(self._desktop, self._root)
        try:
            library = doc.BasicLibraries.getByName("Standard")
            library.insertByName("TEST_SCENARIOS", "Option VBASupport 1\n" + function_macro(cases))
            return self.invoke(doc, "TEST_SCENARIOS", "RunFunctionCases")
        finally:
            doc.close(True)

    @staticmethod
    def invoke(doc: Any, module: str, procedure: str) -> str:
        script = doc.getScriptProvider().getScript(
            f"vnd.sun.star.script:Standard.{module}.{procedure}?language=Basic&location=document")
        return str(script.invoke((), (), ())[0])

    def run_scenario(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                     steps: Sequence[Mapping[str, Any]], operation: str = "run") -> ScenarioRun:
        doc = self._lo.open_engine_document(self._desktop, self._root)
        self.deleted.clear()
        self.loads = []
        try:
            self.write_inputs(doc, inputs, mapping)
            self.apply_all(doc, steps, inputs, mapping)
            return self.run_and_read(doc, operation)
        finally:
            doc.close(True)

    def run_and_read(self, doc: Any, operation: str = "run") -> ScenarioRun:
        line = self.pressed if operation == "none" else self._lo.run_macro(doc, BUTTONS[operation])
        self.pressed = ""
        positions = self.try_read(doc, "Positions_Header")
        run = ScenarioRun(line, self.try_read(doc, "Checks_Header"), self.try_results(doc),
                          None if positions is None else [r for r in positions if r.get("Kind") == "TRANSACTION"],
                          positions, self.try_read(doc, "LegCalc_Header"))
        for key, sheet in RECON_SHEETS.items():
            run.recon[key] = self.try_read_recon(doc, f"{sheet}_Header")
            try:
                found, column, row = self.origin(doc, f"{sheet}_RunInfo")
                run.recon_info[key] = found.getCellByPosition(column, row).String
            except Exception:  # a missing name leaves the line unread, which the expectation shows
                run.recon_info[key] = ""
        try:
            doc.calculateAll()
            run.summary = self.read_summary(doc)
        except Exception:
            run.summary = {}
        try:
            run.dashboard = self.read_dashboard(doc)
        except Exception:  # a missing sheet leaves the Dashboard unread, which dashboard_findings reports
            run.dashboard = None
        run.loads, self.loads = self.loads, []
        run.bank = {key: self.try_read(doc, f"{sheet}_Header") for key, sheet in BANK_SHEETS.items()}
        run.fx = self.try_read(doc, "FX_Table")
        self.read_rate_formulas(doc, run.fx)
        try:
            run.print_header = self.invoke(doc, "M_Main", "PrintHeaderText")
        except Exception:  # a missing function leaves the header unread, which header_failures reports
            run.print_header = None
        run.shaded = self.read_shading(doc)
        try:
            found, column, row = self.origin(doc, "Results_Status")
            run.results_status = found.getCellByPosition(column, row).String
        except Exception:  # a missing name leaves the line unread, which the expectation shows
            run.results_status = None
        return run

    def run_template(self) -> ScenarioRun:
        """Run the template as built, its demo portfolio unchanged."""
        doc = self._lo.open_engine_document(self._desktop, self._root)
        try:
            return self.run_and_read(doc)
        finally:
            doc.close(True)

    def input_geometry(self, doc: Any) -> input_rules.Geometry:
        """Where the input tables of the document are: below the names of their headers."""
        tables = json.loads((self._root / TABLES).read_text(encoding="utf-8"))

        def below(name: str, size: int) -> input_rules.Rows:
            header = self.origin(doc, name)[2] + 1  # the sheet row of the header
            return input_rules.Rows(header + 1, header + size)

        return input_rules.Geometry(
            netting_sets=below("NettingSets_Header", input_rules.NS_ROWS),
            transactions=below("Transactions_Header", input_rules.TX_ROWS),
            haircuts=below("HC_Table", len(tables["haircuts"])), risk_weights=below("RW_Table", len(tables["risk_weights"])),
            fx=below("FX_Table", input_rules.FX_ROWS))

    def formula_parser(self, doc: Any) -> Any:
        """A parser of formulas as Excel writes them (OOXML names, A1 references with sheet!)."""
        uno = self._lo.uno
        parser = doc.createInstance("com.sun.star.sheet.FormulaParser")
        mapper = doc.createInstance("com.sun.star.sheet.FormulaOpCodeMapper")
        names = mapper.getAvailableMappings(uno.getConstantByName("com.sun.star.sheet.FormulaLanguage.OOXML"),
                                            uno.getConstantByName("com.sun.star.sheet.FormulaMapGroup.ALL_EXCEPT_SPECIAL"))
        uno.invoke(parser, "setPropertyValue",
                   ("OpCodeMap", uno.Any("[]com.sun.star.sheet.FormulaOpCodeMapEntry", names)))
        parser.setPropertyValue("FormulaConvention",
                                uno.getConstantByName("com.sun.star.sheet.AddressConvention.XL_OOX"))
        return parser

    @staticmethod
    def last_used_row(sheet: Any, rows: input_rules.Rows, first_column: str, last_column: str) -> int:
        """The last sheet row of rows with a value in the columns, or the row above them."""
        block = sheet.getCellRangeByPosition(fixture_keys.column_index(first_column), rows.first - 1,
                                             fixture_keys.column_index(last_column), rows.last - 1).getDataArray()
        used = [offset for offset, values in enumerate(block) if any(value not in ("", None) for value in values)]
        return rows.first + used[-1] if used else rows.first - 1

    def read_shading(self, doc: Any) -> list[tuple[str, int]] | None:
        """Each (rule, sheet row) of tools/input_rules.py that would shade its cell (#372), evaluated in spare
        columns of the input sheets on the rows in use and the row below them; None when it cannot be done."""
        try:
            geometry = self.input_geometry(doc)
            parser = self.formula_parser(doc)
            uno = self._lo.uno
            spans = {"NettingSets": ("C", "P"), "Transactions": ("C", "S")}
            placed: list[tuple[input_rules.Rule, Any, int, range]] = []
            for index, rule in enumerate(input_rules.rules(geometry)):
                sheet = self.unlocked(doc.Sheets.getByName(rule.sheet))
                last = rule.rows.last
                if rule.sheet in spans:
                    last = min(last, self.last_used_row(sheet, rule.rows, *spans[rule.sheet]) + 1)
                rows = range(rule.rows.first, last + 1)
                column = SCRATCH_COLUMN + index
                for row in rows:
                    address = uno.createUnoStruct("com.sun.star.table.CellAddress", sheet.RangeAddress.Sheet,
                                                  column, row - 1)
                    sheet.getCellByPosition(column, row - 1).setTokens(parser.parseFormula(rule.at(row), address))
                placed.append((rule, sheet, column, rows))
            doc.calculateAll()
            shaded: list[tuple[str, int]] = []
            for rule, sheet, column, rows in placed:
                area = sheet.getCellRangeByPosition(column, rows.start - 1, column, rows.stop - 2)
                shaded += [(rule.id, row) for row, (value,) in zip(rows, area.getDataArray()) if value == 1]
                area.clearContents(run_fixtures.CLEAR_FLAGS)
            return shaded
        except Exception:  # a sheet or a name a step removed: the shading is unread, which the case shows
            return None

    def read_rate_formulas(self, doc: Any, fx: list[dict[str, Any]] | None) -> None:
        """Each rate of the FX table as entered (a formula, or the number as text), under FX_RATE_FORMULA;
        nothing for a table without the rate header, which a scenario may rename on purpose."""
        if not fx:
            return
        sheet, first, top = self.origin(doc, "FX_Table")
        titles = list(sheet.getCellRangeByPosition(first, top, first + 10, top).getDataArray()[0])
        if FX_RATE_HEADER not in titles:
            return
        column = first + titles.index(FX_RATE_HEADER)
        for index, row in enumerate(fx, start=1):
            row[FX_RATE_FORMULA] = sheet.getCellByPosition(column, top + index).getFormula()

    @staticmethod
    def read_dashboard(doc: Any) -> dict[str, Any]:
        """Home and the Dashboard, at the cells tools/build_template.py writes: the run state of each,
        then the figures of the Dashboard by block, every figure also under its label in `figures`."""
        cells = doc.Sheets.getByName("Dashboard").getCellRangeByPosition(2, 0, 10, 40).getDataArray()
        home = doc.Sheets.getByName("Home").getCellRangeByPosition(2, 0, 3, 30).getDataArray()

        def count(value: Any) -> Any:
            return int(value) if isinstance(value, float) else value

        shown: dict[str, Any] = {"state": cells[3][1], "home_state": home[22][1], "home_sets": home[24][1],
                                 "figures": {}}
        for row in range(8, 14):
            if row != 11:  # the row of the refused netting sets, a part of INVALID
                shown[str(cells[row][0]).split(" (")[0].strip()] = count(cells[row][1])
            shown["figures"][str(cells[row][0]).strip()] = cells[row][1]
        shown["E*"], shown["withheld"] = cells[8][6], count(cells[9][6])
        for row in range(8, 12):
            shown["figures"][str(cells[row][5])] = cells[row][6]
        shown["regime"] = {str(cells[row][0]).split(" ")[0]: [count(cells[row][1]), cells[row][2],
                                                               count(cells[row][3])] for row in (17, 18)}
        shown["class"] = {str(cells[row][5]).split(" ")[0]: [count(cells[row][6]), cells[row][7],
                                                              count(cells[row][8])] for row in range(17, 21)}
        shown["top"] = [[cells[row][5], cells[row][7]] for row in range(24, 34)]
        shown["checks"] = {str(cells[row][0]): count(cells[row][1]) for row in range(24, 27)}
        shown["recon"] = {str(cells[row][0]): [count(value) for value in cells[row][1:4]] for row in (30, 31)}
        for block in ("regime", "class"):
            for code, values in shown[block].items():
                shown["figures"].update({f"{block} {code} {k}": v for k, v in enumerate(values)})
        shown["figures"].update({f"top {k}": value for k, (_, value) in enumerate(shown["top"])})
        shown["figures"].update({f"reconciliation {label} {k}": value for label, values in shown["recon"].items()
                                 for k, value in enumerate(values)})
        return shown

    @staticmethod
    def read_summary(doc: Any) -> dict[str, dict[str, Any]]:
        """ReconSummary, block by block: the rows shown of each class, the sum and largest of the absolute
        differences of DIFFERENCE, and the five largest differences as [ID, figure, difference]."""
        sheet = doc.Sheets.getByName("ReconSummary")
        cells = sheet.getCellRangeByPosition(2, 0, 8, 200).getDataArray()
        blocks: list[dict[str, Any]] = []
        for index, row in enumerate(cells):
            if row[0] == "Result" and row[1] == "Rows shown":
                blocks.append({"counts": {}, "largest": []})
            elif blocks and row[0] in RECON_CLASSES and row[0] not in blocks[-1]["counts"]:
                blocks[-1]["counts"][row[0]] = int(row[1])
                if row[0] == "DIFFERENCE":
                    blocks[-1]["difference_sum"], blocks[-1]["difference_max"] = row[2], row[3]
            elif blocks and row[0] == "Largest differences":
                for rank in cells[index + 1:index + 6]:
                    if isinstance(rank[4], float) and rank[4] > 0:
                        blocks[-1]["largest"].append([rank[2], rank[3], round(rank[4], 6)])
        return dict(zip(("netting", "transaction"), blocks, strict=False))

    def run_lifecycle(self, inputs: fixture_keys.PrototypeInputs, mapping: fixture_keys.KeyTables,
                      phases: Sequence[Phase]) -> tuple[list[ScenarioRun], dict[int, ScenarioRun]]:
        """Run the phases one after the other in one document; then, for each phase that must match a
        fresh run, a new document given the steps of every phase up to it and run once."""
        runs: list[ScenarioRun] = []
        doc = self._lo.open_engine_document(self._desktop, self._root)
        self.deleted.clear()
        self.loads = []
        try:
            self.write_inputs(doc, inputs, mapping)
            for phase in phases:
                self.apply_all(doc, phase.steps, inputs, mapping)
                runs.append(self.run_and_read(doc))
        finally:
            doc.close(True)
        fresh: dict[int, ScenarioRun] = {}
        for number, phase in enumerate(phases, 1):
            if not phase.matches_fresh:
                continue
            doc = self._lo.open_engine_document(self._desktop, self._root)
            self.deleted.clear()
            self.loads = []
            try:
                self.write_inputs(doc, inputs, mapping)
                for earlier in phases[:number]:
                    self.apply_all(doc, earlier.steps, inputs, mapping)
                fresh[number] = self.run_and_read(doc)
            finally:
                doc.close(True)
        return runs, fresh

    def apply_all(self, doc: Any, steps: Sequence[Mapping[str, Any]], inputs: fixture_keys.PrototypeInputs,
                  mapping: fixture_keys.KeyTables) -> None:
        for step in steps:
            if step["op"] == "reload":
                self.write_inputs(doc, inputs, mapping)
            elif step["op"] == "copy_to_bank":
                self.copy_to_bank(doc)
            elif step["op"] in ("load_bank", "clear_bank", "rebase_fx"):
                self.bank_step(doc, step)
            elif step["op"] == "download_prices":
                self.download_step(doc, step)
            elif step["op"] == "press":
                self.pressed = self._lo.run_macro(doc, BUTTONS[step["button"]])
            else:
                self.apply(doc, step)

    def bank_step(self, doc: Any, step: Mapping[str, Any]) -> None:
        """Load a file of tests/bankfiles into a bank sheet, or clear the sheet, through the macros the
        buttons use without their dialogs (M_Main.LoadBankFile_Silent, ClearBank_Silent); keep the result
        line and Checks as they are then."""
        args: tuple[Any, ...]
        if step["op"] == "load_bank":
            procedure, args = "LoadBankFile_Silent", (step["sheet"], str(self._root / BANK_FILES / step["file"]))
        elif step["op"] == "rebase_fx":
            # Rebase the FX table on a currency, or on the reporting currency (#397), as the question does
            procedure, args = "RebaseFxTable_Silent", (str(step.get("currency", "")),)
        else:
            procedure, args = "ClearBank_Silent", (step["sheet"],)
        script = doc.getScriptProvider().getScript(
            f"vnd.sun.star.script:Standard.M_Main.{procedure}?language=Basic&location=document")
        line = str(script.invoke(args, (), ())[0])
        self.loads.append({"line": line, "checks": self.try_read(doc, "Checks_Header")})

    def download_step(self, doc: Any, step: Mapping[str, Any]) -> None:
        """Run Download prices without its dialog (M_Main.DownloadClosingPrices_Silent, #397), with its test
        seams set by a small module: the answer of the ECB stands in for the network, or a fault for a
        failure; keep the result line, or the error it raised, as a bank step keeps its own."""
        fault = str(step.get("fault", "ecb-answer" if "ecb_answer" in step else ""))
        answer = "\n".join(step.get("ecb_answer", []))

        def basic(text: str) -> str:
            return '"' + text.replace('"', '""').replace("\n", '" & Chr(10) & "') + '"'

        module = "\n".join([
            "Option VBASupport 1", "Option Explicit",
            "Public Function RunDownload() As String",
            "    On Error GoTo Failed",
            f"    gTestFault = {basic(fault)}",
            f"    gTestEcbAnswer = {basic(answer)}",
            f"    RunDownload = DownloadClosingPrices_Silent({basic(str(step.get('source', '')))})",
            '    gTestFault = ""', '    gTestEcbAnswer = ""', "    Exit Function",
            "Failed:",
            '    RunDownload = "ERROR: " & Err.Description',
            '    gTestFault = ""', '    gTestEcbAnswer = ""',
            "End Function", ""])
        library = doc.BasicLibraries.getByName("Standard")
        if library.hasByName("TEST_PRICES"):
            library.removeByName("TEST_PRICES")
        library.insertByName("TEST_PRICES", module)
        script = doc.getScriptProvider().getScript(
            "vnd.sun.star.script:Standard.TEST_PRICES.RunDownload?language=Basic&location=document")
        line = str(script.invoke((), (), ())[0])
        self.loads.append({"line": line, "checks": self.try_read(doc, "Checks_Header")})

    def copy_to_bank(self, doc: Any) -> None:
        """Run the engine and enter its own figures on the two bank sheets, as an outside file would give
        them: every figure Results shows for a netting set, E and C of each transaction from its OK legs on
        LegCalc, and the three figures of each transaction row of Positions."""
        self._lo.run_macro(doc, "RunEngine")
        results = [r for r in self.read_table(doc, "Results_Header") if r.get("MNA") in ("Y", "N")]
        figures = ["Sum E (lent)", "Sum C (received)", "Net exposure", "Gross exposure", "N (issues)", "0.4 x net",
                   "0.6 x gross / sqrt(N)", "FX term", "E* (EAD)"]
        sheet, first, top = self.origin(doc, "BankNettingSets_Header")
        sheet = self.unlocked(sheet)
        for offset, row in enumerate(results, 1):
            sheet.getCellByPosition(first, top + offset).setString(str(row["NettingSetID"]))
            for index, key in enumerate(figures, 1):
                if isinstance(row.get(key), float):
                    sheet.getCellByPosition(first + index, top + offset).setValue(row[key])
        sums: dict[str, dict[str, Any]] = {}
        for leg in self.read_table(doc, "LegCalc_Header"):
            entry = sums.setdefault(str(leg["TransactionID"]), {"ns": leg["NettingSetID"], "E": 0.0, "C": 0.0,
                                                                  "ok": False})
            if leg["Status"] == "OK":
                entry["ok"] = True
                entry["E" if leg["Side"] == "LENT" else "C"] += float(leg["Value (rep ccy)"])
        single = {str(r["Position"]): r for r in self.read_table(doc, "Positions_Header") if r["Kind"] == "TRANSACTION"}
        sheet, first, top = self.origin(doc, "BankTransactions_Header")
        sheet = self.unlocked(sheet)
        offset = 0
        for ident, entry in sums.items():
            if not entry["ok"]:
                continue
            offset += 1
            sheet.getCellByPosition(first, top + offset).setString(ident)
            sheet.getCellByPosition(first + 1, top + offset).setString(str(entry["ns"]))
            sheet.getCellByPosition(first + 2, top + offset).setValue(entry["E"])
            sheet.getCellByPosition(first + 3, top + offset).setValue(entry["C"])
            for index, key in enumerate(("E x (1 + H)", "C x (1 - H - Hfx)", "E* (transaction)"), 4):
                if ident in single and isinstance(single[ident].get(key), float):
                    sheet.getCellByPosition(first + index, top + offset).setValue(single[ident][key])

    def try_read(self, doc: Any, header: str) -> list[dict[str, Any]] | None:
        try:
            return self.read_table(doc, header)
        except Exception:  # a missing sheet or name leaves the table unreadable, which is the finding
            return None

    def try_read_recon(self, doc: Any, header: str) -> list[dict[str, Any]] | None:
        """A reconciliation table: a row without an ID (INVALID INPUT) is a row, so the table
        ends at the first row that is blank in every column, not at the first blank ID."""
        try:
            sheet, first, top = self.origin(doc, header)
            titles = sheet.getCellRangeByPosition(first, top, first + 40, top).getDataArray()[0]
            width = next((i for i, title in enumerate(titles) if title == ""), len(titles))
            data = sheet.getCellRangeByPosition(first, top + 1, first + width - 1,
                                                top + run_fixtures.TABLE_LIMIT).getDataArray()
        except Exception:  # a missing sheet or name leaves the table unreadable, which is the finding
            return None
        rows = []
        for values in data:
            if all(value == "" for value in values):
                break
            rows.append(dict(zip(titles[:width], values, strict=True)))
        return rows

    def try_results(self, doc: Any) -> dict[str, dict[str, Any]] | None:
        try:
            return self.read_results(doc)
        except Exception:
            return None

    def apply(self, doc: Any, step: Mapping[str, Any]) -> None:
        op = step["op"]
        if op == "delete_sheet":
            doc.Sheets.removeByName(step["sheet"])
        elif op == "delete_name":
            named = doc.NamedRanges.getByName(step["name"])
            self.deleted[step["name"]] = (named.getContent(), named.getReferencePosition(), named.getType())
            doc.NamedRanges.removeByName(step["name"])
        elif op == "restore_names":
            for name, (content, position, kind) in self.deleted.items():
                doc.NamedRanges.addNewByName(name, content, position, kind)
            self.deleted.clear()
        elif op == "set_name":
            sheet, column, row = self.origin(doc, step["name"])
            self.put(self.unlocked(sheet).getCellByPosition(column, row), step["value"])
        elif op == "hide_rows":
            sheet, _, top = self.origin(doc, step["table"])
            for row in range(top + int(step["first_row"]), top + int(step["last_row"]) + 1):
                sheet.Rows.getByIndex(row).IsVisible = False
        elif op == "insert_rows":  # as a user extends a table, the sheet unprotected
            sheet, _, top = self.origin(doc, step["table"])
            self.unlocked(sheet).Rows.insertByIndex(top + int(step["row"]), int(step["count"]))
        elif op == "set":
            sheet, _, top = self.origin(doc, step["table"])
            cell = self.unlocked(sheet).getCellByPosition(
                fixture_keys.column_index(step["column"]), top + int(step["row"]))
            self.put(cell, step["value"])
        else:  # clear
            sheet, _, top = self.origin(doc, step["table"])
            self.unlocked(sheet).getCellRangeByPosition(
                fixture_keys.column_index(step["first_column"]), top + int(step["first_row"]),
                fixture_keys.column_index(step["last_column"]),
                top + int(step["last_row"])).clearContents(run_fixtures.CLEAR_FLAGS)

    @staticmethod
    def unlocked(sheet: Any) -> Any:
        if sheet.isProtected():
            sheet.unprotect("")
        return sheet

    @staticmethod
    def put(cell: Any, value: object) -> None:
        if value is None:
            cell.clearContents(run_fixtures.CLEAR_FLAGS)
        elif isinstance(value, bool):
            cell.setFormula("=TRUE()" if value else "=FALSE()")
        elif isinstance(value, (int, float)):
            cell.setValue(float(value))
        elif isinstance(value, dict):
            cell.setFormula(str(value["formula"]))
        else:
            cell.setString(str(value))


if __name__ == "__main__":
    sys.exit(main())
