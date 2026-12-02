"""Tests of run_tests.py: how the exit status of each suite and of the whole run is read."""

from __future__ import annotations

import contextlib
import io
import unittest
from collections.abc import Sequence
from pathlib import Path

import run_tests as rt

ROOT = Path(__file__).resolve().parents[1]


class Runner:
    """Answers a command by the name of its script and records what was run."""

    def __init__(self, **codes: int) -> None:
        self.codes = codes
        self.ran: list[str] = []

    def __call__(self, command: Sequence[str], root: Path) -> int:
        name = Path(command[1]).stem
        self.ran.append(name)
        return self.codes.get(name, 0)


def run(argv: Sequence[str], runner: Runner) -> tuple[int, str]:
    buffer = io.StringIO()
    with contextlib.redirect_stdout(buffer):
        status = rt.main(argv, runner)
    return status, buffer.getvalue()


class StatusTests(unittest.TestCase):
    def test_every_suite_passing_is_a_pass_and_exits_0(self) -> None:
        runner = Runner()
        status, out = run([], runner)
        self.assertEqual(status, 0)
        self.assertEqual(runner.ran, ["check", "run_fixtures", "run_scenarios"])
        self.assertIn("TESTS PASS", out)

    def test_one_failure_exits_1_and_every_suite_still_runs(self) -> None:
        runner = Runner(run_fixtures=1)
        status, out = run([], runner)
        self.assertEqual(status, 1)
        self.assertEqual(runner.ran, ["check", "run_fixtures", "run_scenarios"])
        self.assertIn("FAIL       fixtures", out)
        self.assertIn("TESTS FAIL", out)

    def test_exit_2_is_incomplete_not_a_pass(self) -> None:
        status, out = run([], Runner(run_scenarios=2))
        self.assertEqual(status, 2)
        self.assertIn("INCOMPLETE scenarios", out)
        self.assertIn("an incomplete run is not a pass", out)

    def test_a_failure_outranks_an_incomplete_suite(self) -> None:
        status, out = run([], Runner(check=1, run_fixtures=2))
        self.assertEqual(status, 1)
        self.assertIn("TESTS FAIL", out)

    def test_any_other_exit_code_is_a_failure(self) -> None:
        for code in (1, 3, 127, -9):
            self.assertEqual(rt.classify(code), rt.FAIL)
        self.assertEqual(rt.classify(0), rt.PASS)
        self.assertEqual(rt.classify(2), rt.INCOMPLETE)

    def test_skipping_libreoffice_runs_only_the_gates_and_is_incomplete(self) -> None:
        runner = Runner()
        status, out = run(["--skip-libreoffice"], runner)
        self.assertEqual(runner.ran, ["check"])
        self.assertEqual(status, 2)
        self.assertIn("skipped by --skip-libreoffice", out)

    def test_a_command_that_cannot_start_is_incomplete(self) -> None:
        self.assertEqual(rt.execute(["/nonexistent/python", "x.py"], ROOT), 2)

    def test_ci_and_the_libreoffice_python_reach_the_commands(self) -> None:
        commands: list[tuple[str, ...]] = []

        def runner(command: Sequence[str], root: Path) -> int:
            commands.append(tuple(command))
            return 0
        buffer = io.StringIO()
        with contextlib.redirect_stdout(buffer):
            rt.main(["--ci", "--lo-python", "/usr/bin/python3"], runner)
        self.assertEqual(commands[0][1:], ("tools/check.py", "--ci"))
        self.assertEqual(commands[1], ("/usr/bin/python3", "tools/run_fixtures.py"))
        self.assertEqual(commands[2], ("/usr/bin/python3", "tools/run_scenarios.py"))

    def test_the_summary_always_says_what_was_not_run(self) -> None:
        _, out = run([], Runner())
        self.assertIn("Not run here: the VBA suites", out)

    def test_no_result_is_not_a_pass(self) -> None:
        self.assertEqual(rt.overall([]), rt.INCOMPLETE)


if __name__ == "__main__":
    unittest.main()
