#!/usr/bin/env python3
"""Run every automated test suite of the repository from one command, with a status that means something.

Three suites, in this order, each a command whose exit status is read the same way:

  gates      python tools/check.py [--ci]     static gates and the tool tests; no LibreOffice
  fixtures   tools/run_fixtures.py            the numerical fixtures against the engine
  scenarios  tools/run_scenarios.py           function cases, workbook scenarios, reconciliations

Exit status of a suite: 0 PASS; 2 INCOMPLETE (it could not run: LibreOffice or its Python bridge
missing, or the suite was skipped); anything else FAIL. The overall status is FAIL if any suite
failed, else INCOMPLETE if any did not run, else PASS; the exit status of this command is 0, 1
or 2 accordingly, so an incomplete run is never read as a pass. Every suite always runs, so one
failure does not hide another.

LibreOffice is not Excel. The VBA suites (tests/modules, run by TEST_Harness in Excel) are not
run here and the summary says so: their evidence is an Excel run recorded with
tools/Record-KSFT-ExcelRun.cmd and checked by tools/check_excel_run.py.

Usage: python tools/run_tests.py [--ci] [--lo-python PATH] [--skip-libreoffice]
  --lo-python  the Python that can import uno and openpyxl (default: this one)
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PASS, FAIL, INCOMPLETE = "PASS", "FAIL", "INCOMPLETE"
EXIT = {PASS: 0, FAIL: 1, INCOMPLETE: 2}
EXCEL_NOTE = ("Not run here: the VBA suites of tests/modules, which need Excel; their evidence is an "
              "Excel run recorded with tools/Record-KSFT-ExcelRun.cmd (tools/check_excel_run.py).")


@dataclass(frozen=True)
class Suite:
    name: str
    command: tuple[str, ...]
    needs_libreoffice: bool


@dataclass(frozen=True)
class Result:
    suite: Suite
    status: str
    exit_code: int | None
    reason: str


def suites(python: str, lo_python: str, ci: bool) -> list[Suite]:
    gates = (python, "tools/check.py") + (("--ci",) if ci else ())
    return [Suite("gates", gates, False),
            Suite("fixtures", (lo_python, "tools/run_fixtures.py"), True),
            Suite("scenarios", (lo_python, "tools/run_scenarios.py"), True)]


def classify(exit_code: int) -> str:
    return PASS if exit_code == 0 else INCOMPLETE if exit_code == 2 else FAIL


def execute(command: Sequence[str], root: Path) -> int:
    """Run one command in the repository; a command that cannot start is an incomplete run."""
    try:
        return subprocess.run(command, cwd=root, check=False).returncode
    except OSError:
        return 2


def run_suites(selected: Sequence[Suite], root: Path, skip_libreoffice: bool,
               runner: Callable[[Sequence[str], Path], int] = execute) -> list[Result]:
    results = []
    for suite in selected:
        if skip_libreoffice and suite.needs_libreoffice:
            results.append(Result(suite, INCOMPLETE, None, "skipped by --skip-libreoffice"))
            continue
        code = runner(suite.command, root)
        status = classify(code)
        reason = {PASS: "", INCOMPLETE: "could not run (exit 2)", FAIL: f"exit {code}"}[status]
        results.append(Result(suite, status, code, reason))
    return results


def overall(results: Sequence[Result]) -> str:
    statuses = {r.status for r in results}
    return FAIL if FAIL in statuses else INCOMPLETE if INCOMPLETE in statuses or not results else PASS


def render(results: Sequence[Result]) -> str:
    lines = ["", "tests: summary"]
    lines += [f"  {r.status:<10} {r.suite.name:<9} {' '.join(r.suite.command)}"
              + (f"  ({r.reason})" if r.reason else "") for r in results]
    final = overall(results)
    lines += [EXCEL_NOTE, f"TESTS {final}" + ("" if final == PASS else "; an incomplete run is not a pass")]
    return "\n".join(lines)


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("--ci", action="store_true", help="pass --ci to tools/check.py (a clean checkout)")
    parser.add_argument("--lo-python", default=sys.executable,
                        help="the Python that can import uno and openpyxl (default: this one)")
    parser.add_argument("--skip-libreoffice", action="store_true",
                        help="skip the two suites that need LibreOffice; the run is then INCOMPLETE")
    parser.add_argument("--root", type=Path, default=ROOT, help="repository root (default: this checkout)")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None,
         runner: Callable[[Sequence[str], Path], int] = execute) -> int:
    args = parse_args(argv)
    results = run_suites(suites(sys.executable, args.lo_python, args.ci), args.root.resolve(),
                         args.skip_libreoffice, runner)
    print(render(results))
    return EXIT[overall(results)]


if __name__ == "__main__":
    sys.exit(main())
