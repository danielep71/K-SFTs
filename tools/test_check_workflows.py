"""Tests of check_workflows.py, and of pr-milestones.yml's script against a fake API."""

from __future__ import annotations

import contextlib
import copy
import io
import os
import re
import subprocess
import unittest
from collections.abc import Callable
from pathlib import Path
from typing import Any
from unittest import mock

import check
import check_workflows as cw

ROOT = Path(__file__).resolve().parents[1]
YAML: Any = cw.load_yaml()


def setUpModule() -> None:
    if YAML is None:
        if os.environ.get("GITHUB_ACTIONS"):
            raise RuntimeError("PyYAML is required on GitHub Actions "
                               "(tools/requirements-quality-ci.txt)")
        raise unittest.SkipTest("PyYAML is not installed; skipped locally only")


class Repository:
    """A mutable copy of the repository's workflows, Dependabot file and documents."""

    def __init__(self) -> None:
        workflows, dependabot, governance, settings = cw.load(ROOT, YAML)
        self.workflows: dict[str, Any] = copy.deepcopy(workflows)
        self.dependabot: Any = copy.deepcopy(dependabot)
        self.governance = governance
        self.settings = settings

    def job(self, workflow: str, job: str) -> Any:
        return self.workflows[workflow]["jobs"][job]

    def on(self, workflow: str) -> Any:
        return cw.triggers(self.workflows[workflow])

    def findings(self) -> list[str]:
        return cw.findings_for(self.workflows, self.dependabot, self.governance, self.settings)


class WorkflowInvariantTests(unittest.TestCase):
    def setUp(self) -> None:
        self.repo = Repository()

    def assertFinding(self, fragment: str) -> None:
        findings = self.repo.findings()
        self.assertTrue(any(fragment in finding for finding in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_repository_passes(self) -> None:
        self.assertEqual(self.repo.findings(), [])

    def test_every_workflow_is_read(self) -> None:
        names = {path.name for path in (ROOT / cw.WORKFLOWS).glob("*.yml")}
        self.assertEqual(set(self.repo.workflows), names)
        self.assertIn(cw.MILESTONES_FILE, names)

    # Actions and checkout
    def test_unpinned_action(self) -> None:
        step = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"][0]
        step["uses"] = "actions/checkout@v7"
        self.assertFinding("`actions/checkout@v7` is not pinned")

    def test_short_sha(self) -> None:
        self.repo.job("labels-drift.yml", "detect")["steps"][0]["uses"] = "actions/checkout@3d3c42e"
        self.assertFinding("not pinned to a 40-character SHA")

    def test_reusable_workflow_must_be_pinned(self) -> None:
        self.repo.workflows["labels-drift.yml"]["jobs"]["reuse"] = {
            "uses": "owner/repo/.github/workflows/x.yml@main", "permissions": {},
            "timeout-minutes": 5}
        self.assertFinding("job reuse: `owner/repo/.github/workflows/x.yml@main`")

    def test_checkout_persisting_credentials(self) -> None:
        step = self.repo.job("labels-sync.yml", "validate")["steps"][0]
        del step["with"]["persist-credentials"]
        self.assertFinding("actions/checkout without persist-credentials: false")
        step["with"]["persist-credentials"] = "false"
        self.assertFinding("actions/checkout without persist-credentials: false")

    # Permissions and timeouts
    def test_missing_workflow_permissions(self) -> None:
        del self.repo.workflows["issue-triage.yml"]["permissions"]
        self.assertFinding("issue-triage.yml: no workflow-level permissions")

    def test_workflow_level_write(self) -> None:
        self.repo.workflows["labels-sync.yml"]["permissions"] = {"contents": "write"}
        self.assertFinding("labels-sync.yml: workflow-level write permission ['contents']")

    def test_missing_timeout(self) -> None:
        del self.repo.job("traffic-history.yml", "alert")["timeout-minutes"]
        self.assertFinding("traffic-history.yml: job alert has no timeout-minutes")

    def test_extra_write_permission(self) -> None:
        job = self.repo.job("repository-integrity.yml", "repository-integrity")
        job["permissions"]["issues"] = "write"
        self.assertFinding("job repository-integrity has write permission ['issues']")

    def test_write_outside_the_allowed_scope(self) -> None:
        self.repo.job("traffic-history.yml", "alert")["permissions"]["contents"] = "write"
        self.assertFinding("job alert has write permission ['contents']")

    def test_write_all(self) -> None:
        self.repo.job("labels-sync.yml", "reconcile")["permissions"] = "write-all"
        self.assertFinding("job reconcile has write permission ['*']")

    def test_allowed_writes_pass(self) -> None:
        for (workflow, job), scopes in cw.ALLOWED_WRITES.items():
            granted = cw.writes(self.repo.job(workflow, job)["permissions"])
            self.assertEqual(granted, set(scopes), f"{workflow}/{job}")

    # The required check
    def test_required_job_with_if(self) -> None:
        self.repo.job("repository-integrity.yml", "repository-integrity")["if"] = "true"
        self.assertFinding("required job repository-integrity has `if`")

    def test_required_job_with_strategy(self) -> None:
        job = self.repo.job("repository-integrity.yml", "repository-integrity")
        job["strategy"] = {"matrix": {"python": ["3.13"]}}
        self.assertFinding("required job repository-integrity has `strategy`")

    def test_path_filter_on_pull_request(self) -> None:
        self.repo.on("repository-integrity.yml")["pull_request"] = {"paths": ["src/**"]}
        self.assertFinding("`pull_request` filters are")

    def test_pull_request_trigger_missing(self) -> None:
        del self.repo.on("repository-integrity.yml")["pull_request"]
        self.assertFinding("`pull_request` filters are 'absent'")

    def test_paths_ignore_on_push(self) -> None:
        self.repo.on("repository-integrity.yml")["push"]["paths-ignore"] = ["docs/**"]
        self.assertFinding("`push` filters are")

    def test_branch_filter_on_pull_request(self) -> None:
        self.repo.on("repository-integrity.yml")["pull_request"] = {"branches": ["main", "release/**"]}
        self.assertFinding("`pull_request` filters are")

    def test_branch_filter_changed_on_push(self) -> None:
        self.repo.on("repository-integrity.yml")["push"]["branches"] = ["main"]
        self.assertFinding("`push` filters are")

    def test_required_check_renamed(self) -> None:
        self.repo.job("repository-integrity.yml", "repository-integrity")["name"] = "Integrity"
        self.assertFinding("0 jobs named `Repository integrity`")

    def test_rulesets_require_another_name(self) -> None:
        self.repo.settings = self.repo.settings.replace(
            "| Required status context | `Repository integrity` |",
            "| Required status context | `Integrity` |")
        self.assertFinding("the rulesets require ['Integrity', 'Repository integrity']")

    def test_required_runtime_not_exact(self) -> None:
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        python = next(step for step in steps
                      if str(step.get("uses", "")).startswith("actions/setup-python@"))
        python["with"]["python-version"] = "3.13"
        self.assertFinding("actions/setup-python `python-version` is '3.13'")
        node = next(step for step in steps
                    if str(step.get("uses", "")).startswith("actions/setup-node@"))
        node["with"]["node-version"] = "22"
        self.assertFinding("actions/setup-node `node-version` is '22'")

    def fixture_step(self) -> dict[str, Any]:
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        return next(step for step in steps if cw.FIXTURE_RUNNER in str(step.get("run", "")))

    def test_required_job_runs_the_numerical_fixtures(self) -> None:
        self.assertIn("test-results/fixture-run", self.fixture_step()["run"])
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        steps.remove(self.fixture_step())
        self.assertFinding("must run tools/run_fixtures.py in exactly one step, not 0")

    def test_numerical_fixtures_run_once(self) -> None:
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        steps.append(dict(self.fixture_step()))
        self.assertFinding("must run tools/run_fixtures.py in exactly one step, not 2")

    def test_numerical_fixture_step_cannot_be_skipped_or_ignored(self) -> None:
        self.fixture_step()["continue-on-error"] = True
        self.assertFinding("the tools/run_fixtures.py step has `continue-on-error`")
        del self.fixture_step()["continue-on-error"]
        self.fixture_step()["if"] = "github.event_name == 'push'"
        self.assertFinding("the tools/run_fixtures.py step has `if`")
        del self.fixture_step()["if"]
        self.repo.job("repository-integrity.yml", "repository-integrity")["continue-on-error"] = True
        self.assertFinding("required job repository-integrity has `continue-on-error`")

    def scenario_step(self) -> dict[str, Any]:
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        return next(step for step in steps if cw.SCENARIO_RUNNER in str(step.get("run", "")))

    def test_required_job_runs_the_scenarios_once(self) -> None:
        self.assertIn("test-results/scenario-run", self.scenario_step()["run"])
        steps = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"]
        steps.append(dict(self.scenario_step()))
        self.assertFinding("must run tools/run_scenarios.py in exactly one step, not 2")
        steps.remove(self.scenario_step())
        steps.remove(self.scenario_step())
        self.assertFinding("must run tools/run_scenarios.py in exactly one step, not 0")

    def test_scenario_step_cannot_be_skipped_or_ignored(self) -> None:
        self.scenario_step()["continue-on-error"] = True
        self.assertFinding("the tools/run_scenarios.py step has `continue-on-error`")
        del self.scenario_step()["continue-on-error"]
        self.scenario_step()["if"] = "github.event_name == 'push'"
        self.assertFinding("the tools/run_scenarios.py step has `if`")

    def test_required_concurrency_per_ref(self) -> None:
        self.repo.workflows["repository-integrity.yml"]["concurrency"] = {
            "group": "repository-integrity-${{ github.ref }}", "cancel-in-progress": True}
        self.assertFinding("repository-integrity.yml: concurrency must group pull requests")

    def test_milestones_single_queue(self) -> None:
        self.repo.workflows["pr-milestones.yml"]["concurrency"] = {
            "group": "pr-milestones", "cancel-in-progress": False}
        self.assertFinding("pr-milestones.yml: concurrency must queue each pull request")

    # labels-sync and pr-milestones
    def test_labels_sync_condition(self) -> None:
        self.repo.job("labels-sync.yml", "reconcile")["if"] = "github.event_name != 'pull_request'"
        self.assertFinding("reconcile's condition no longer checks the default branch")

    def test_milestones_events(self) -> None:
        self.repo.on("pr-milestones.yml")["pull_request"] = None
        self.assertFinding("pr-milestones.yml: events changed")

    def test_milestones_does_not_use_pull_request_target(self) -> None:
        # GitHub blocks pull_request_target on public repositories by default.
        events = self.repo.on("pr-milestones.yml")
        events["pull_request_target"] = events.pop("pull_request")
        self.assertFinding("pr-milestones.yml: events changed")

    def test_milestones_condition_keeps_the_fork_guard(self) -> None:
        job = self.repo.job("pr-milestones.yml", "reconcile")
        job["if"] = job["if"].replace(
            " && github.event.pull_request.head.repo.full_name == github.repository", "")
        self.assertFinding("pr-milestones.yml: reconcile's condition must be")

    def test_milestones_workflow_permissions(self) -> None:
        self.repo.workflows["pr-milestones.yml"]["permissions"] = {"contents": "read"}
        self.assertFinding("pr-milestones.yml: workflow-level permissions must be {}")

    def test_milestones_job_permissions(self) -> None:
        self.repo.job("pr-milestones.yml", "reconcile")["permissions"]["contents"] = "read"
        self.assertFinding("reconcile's permissions must be pull-requests: write")

    def test_milestones_condition(self) -> None:
        self.repo.job("pr-milestones.yml", "reconcile")["if"] = "always()"
        self.assertFinding("pr-milestones.yml: reconcile's condition must be")

    def test_milestones_second_step(self) -> None:
        steps = self.repo.job("pr-milestones.yml", "reconcile")["steps"]
        steps.insert(0, {"uses": "actions/checkout@" + "0" * 40,
                         "with": {"persist-credentials": False}})
        self.assertFinding("reconcile must have a single inline `run` step")

    def test_milestones_expression_in_code(self) -> None:
        step = self.repo.job("pr-milestones.yml", "reconcile")["steps"][0]
        step["run"] = step["run"].replace("import json", "import json  # ${{ github.head_ref }}")
        self.assertFinding("the inline code contains `${{`")

    def test_traffic_app_credentials_stay_in_their_steps(self) -> None:
        workflow = self.repo.workflows["traffic-history.yml"]
        jobs = workflow["jobs"]
        collect = jobs["collect"]
        steps = collect["steps"]
        key = "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}"
        token = "${{ steps.app-token.outputs.token }}"
        with_key = [step for step in steps if "TRAFFIC_APP_PRIVATE_KEY" in str(step)]
        self.assertEqual([step["name"] for step in with_key],
                         ["Check the traffic App configuration", "Create the traffic App token"])
        config, mint = with_key
        self.assertEqual(config["env"], {
            "CLIENT_ID": "${{ vars.TRAFFIC_APP_CLIENT_ID }}",
            "HAS_KEY": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY != '' }}",
        })
        self.assertNotIn(key, str(config))
        self.assertEqual(mint["id"], "app-token")
        self.assertTrue(mint["uses"].startswith("actions/create-github-app-token@"))
        self.assertEqual(mint["with"], {
            "client-id": "${{ vars.TRAFFIC_APP_CLIENT_ID }}",
            "private-key": key,
            "permission-administration": "read",
        })
        with_token = [step for step in steps if token in str(step)]
        self.assertEqual([step["name"] for step in with_token],
                         ["Fetch traffic from the GitHub API"])
        fetch = with_token[0]
        self.assertEqual(fetch["env"]["TRAFFIC_TOKEN"], token)
        self.assertNotRegex(fetch["run"], r"\bpython|\.py\b|source/")
        self.assertNotRegex(fetch["run"], r"TRAFFIC_TOKEN.*GITHUB_(ENV|OUTPUT)")
        self.assertLess(steps.index(config), steps.index(mint))
        self.assertLess(steps.index(mint), steps.index(fetch))
        self.assertEqual(collect["environment"], "analytics")
        self.assertNotIn("secrets.TRAFFIC_TOKEN", str(workflow))
        # Removing the three authorized steps also checks workflow/job-level
        # env, outputs and any other job for accidental credential exposure.
        outside = copy.deepcopy(workflow)
        outside["jobs"]["collect"]["steps"] = [
            step for step in steps if step not in (config, mint, fetch)]
        self.assertNotIn("TRAFFIC_APP_PRIVATE_KEY", str(outside))
        self.assertNotIn("app-token.outputs", str(outside))
        self.assertNotIn("environment", jobs["alert"])
        self.assertNotIn("secrets.", str(jobs["alert"]))

    def test_traffic_app_configuration_missing_values_fail_clearly(self) -> None:
        steps = self.repo.job("traffic-history.yml", "collect")["steps"]
        config = next(step for step in steps
                      if step["name"] == "Check the traffic App configuration")
        for client_id, has_key in (("", "false"), ("", "true"),
                                   ("test-client", "false"), ("test-client", "true")):
            with self.subTest(client_id=client_id, has_key=has_key):
                result = subprocess.run(
                    ["bash", "-e", "-c", config["run"]], capture_output=True, text=True,
                    env={"CLIENT_ID": client_id, "HAS_KEY": has_key}, check=False)
                if client_id and has_key == "true":
                    self.assertEqual(result.returncode, 0)
                    self.assertEqual(result.stdout, "")
                else:
                    self.assertNotEqual(result.returncode, 0)
                    self.assertIn("::error::TRAFFIC_APP_CLIENT_ID or TRAFFIC_APP_PRIVATE_KEY "
                                  "is not set in the analytics environment", result.stdout)

    # Dependabot
    # The external link check
    def test_link_check_on_pull_request(self) -> None:
        self.repo.on("link-check.yml")["pull_request"] = {"branches": ["main"]}
        self.assertFinding("link-check.yml: events must be exactly")

    def test_link_check_without_schedule(self) -> None:
        del self.repo.on("link-check.yml")["schedule"]
        self.assertFinding("link-check.yml: events must be exactly")

    def test_link_check_permissions(self) -> None:
        self.repo.workflows["link-check.yml"]["permissions"] = {"issues": "read"}
        self.assertFinding("link-check.yml: workflow-level permissions must be")
        self.repo.job("link-check.yml", "external-links")["permissions"]["issues"] = "read"
        self.assertFinding("link-check.yml: job external-links's permissions must be")

    def test_codeql_pr_job_writes(self) -> None:
        self.repo.job("codeql.yml", "analyze-pr")["permissions"]["security-events"] = "write"
        self.assertFinding("analyze-pr must not hold a write permission")

    def test_codeql_pr_job_uploads(self) -> None:
        steps = self.repo.job("codeql.yml", "analyze-pr")["steps"]
        analyze = next(s for s in steps if "codeql-action/analyze@" in s.get("uses", ""))
        del analyze["with"]["upload"]
        self.assertFinding("analyze-pr must analyse once with `upload: never`")

    def test_codeql_conditions(self) -> None:
        self.repo.job("codeql.yml", "analyze")["if"] = "always()"
        self.assertFinding("analyze's condition must be: github.event_name != 'pull_request'")
        del self.repo.workflows["codeql.yml"]["jobs"]["analyze-pr"]
        self.assertFinding("codeql.yml: jobs must be exactly")

    def test_link_check_missing(self) -> None:
        del self.repo.workflows["link-check.yml"]
        self.assertFinding("link-check.yml: not found")

    def test_dependabot_duplicate_ecosystem(self) -> None:
        self.repo.dependabot["updates"].append(copy.deepcopy(self.repo.dependabot["updates"][1]))
        self.assertFinding("`pip` is covered 2 times")

    def test_dependabot_missing_ecosystem(self) -> None:
        del self.repo.dependabot["updates"][0]
        self.assertFinding("`github-actions` is covered 0 times")

    def test_dependabot_milestone(self) -> None:
        self.repo.dependabot["updates"][0]["milestone"] = 4
        self.assertFinding("`github-actions` sets a milestone")

    def test_dependabot_cooldown(self) -> None:
        del self.repo.dependabot["updates"][0]["cooldown"]
        self.assertFinding("`github-actions` must set cooldown.default-days to 14")
        self.repo.dependabot["updates"][1]["cooldown"] = {"default-days": 7}
        self.assertFinding("`pip` must set cooldown.default-days to 14")

    def test_dependabot_priorities(self) -> None:
        self.repo.dependabot["updates"][1]["labels"].append("P2")
        self.assertFinding("`pip` has priorities ['P2', 'P3']")
        self.repo.dependabot["updates"][1]["labels"] = ["ci"]
        self.assertFinding("`pip` has priorities []")


def quiet_main() -> int:
    with contextlib.redirect_stdout(io.StringIO()):
        return cw.main(["--root", str(ROOT)])


class StrictLoaderTests(unittest.TestCase):
    def test_duplicate_key_is_rejected(self) -> None:
        text = "permissions:\n  issues: write\n  contents: read\n  issues: read\n"
        with self.assertRaisesRegex(YAML.YAMLError, r"duplicate key\(s\) \['issues'\]"):
            YAML.load(text, Loader=cw.strict_loader(YAML))

    def test_on_key_is_read(self) -> None:
        workflow = YAML.load("on:\n  push: {}\n", Loader=cw.strict_loader(YAML))
        self.assertEqual(cw.triggers(workflow), {"push": {}})


class MissingYamlTests(unittest.TestCase):
    def test_fails_on_github_actions(self) -> None:
        with mock.patch.object(cw, "load_yaml", return_value=None), \
                mock.patch.dict(os.environ, {"GITHUB_ACTIONS": "true"}):
            self.assertEqual(quiet_main(), 1)

    def test_skipped_locally(self) -> None:
        env = {key: value for key, value in os.environ.items() if key != "GITHUB_ACTIONS"}
        with mock.patch.object(cw, "load_yaml", return_value=None), \
                mock.patch.dict(os.environ, env, clear=True):
            self.assertEqual(quiet_main(), 2)

    def test_gate_runs_on_github_actions(self) -> None:
        with mock.patch("importlib.util.find_spec", return_value=None):
            with mock.patch.dict(os.environ, {"GITHUB_ACTIONS": "true"}):
                self.assertTrue(check.available("pyyaml"))
            env = {key: value for key, value in os.environ.items() if key != "GITHUB_ACTIONS"}
            with mock.patch.dict(os.environ, env, clear=True):
                self.assertFalse(check.available("pyyaml"))


REPOSITORY = "owner/repo"


class FakeGitHub:
    """The issues and pulls endpoints the milestone script uses, over live state."""

    def __init__(self, prs: dict[int, Any], issues: dict[int, Any]) -> None:
        self.items: dict[int, dict[str, Any]] = {}
        for number, milestone in prs.items():
            self.items[number] = {"number": number, "milestone": milestone, "pull_request": {}}
        for number, milestone in issues.items():
            self.items[number] = {"number": number, "milestone": milestone}
        self.patched: list[int] = []
        self.pages: list[int] = []
        self.stale: set[int] = set()  # PATCH answers success but the state keeps the milestone

    def __call__(self, method: str, path: str, data: Any = None) -> Any:
        item = re.fullmatch(rf"/repos/{REPOSITORY}/issues/(\d+)", path)
        if item:
            number = int(item.group(1))
            if method == "PATCH":
                self.patched.append(number)
                if number in self.stale:
                    return {**copy.deepcopy(self.items[number]), **data}
                self.items[number].update(data)
            return copy.deepcopy(self.items[number])
        if method == "GET" and path.startswith(f"/repos/{REPOSITORY}/pulls?"):
            # [?&]page= : a bare page= would match per_page= first.
            page = int(re.search(r"[?&]page=(\d+)", path).group(1))  # type: ignore[union-attr]
            size = int(re.search(r"[?&]per_page=(\d+)", path).group(1))  # type: ignore[union-attr]
            self.pages.append(page)
            prs = sorted(n for n, i in self.items.items() if "pull_request" in i)
            return [{"number": n, "milestone": self.items[n]["milestone"]}
                    for n in prs[(page - 1) * size:page * size]]
        raise AssertionError(f"unexpected request {method} {path}")

    def milestones(self, *, pulls: bool) -> dict[int, Any]:
        return {n: i["milestone"] for n, i in self.items.items()
                if ("pull_request" in i) == pulls}


class MilestoneScriptTests(unittest.TestCase):
    def setUp(self) -> None:
        workflow = Repository().workflows[cw.MILESTONES_FILE]
        source = cw.milestone_script(workflow)
        assert source is not None
        namespace: dict[str, Any] = {"__name__": "pr_milestones"}
        exec(compile(source, cw.MILESTONES_FILE, "exec"), namespace)
        self.script: Callable[[Any, str, Any], Any] = namespace["reconcile"]
        self.summary: Callable[[Any], str] = namespace["summary"]

    def reconcile(self, api: FakeGitHub, repository: str, event: Any) -> Any:
        with contextlib.redirect_stdout(io.StringIO()):
            return self.script(api, repository, event)

    def test_removal_is_read_back(self) -> None:
        api = FakeGitHub({5: {"number": 2, "title": "v0.3.0"}}, {})
        api.stale.add(5)
        with self.assertRaisesRegex(ValueError, "still has a milestone after the read-back"):
            self.reconcile(api, REPOSITORY, {"number": 5, "pull_request": {}})

    def test_removed_milestones_are_summarized(self) -> None:
        api = FakeGitHub({5: {"number": 2, "title": "v0.3.0"}, 6: None,
                          7: {"number": 3, "title": "a|b\\c\nd"}}, {})
        removed = self.reconcile(api, REPOSITORY, {"schedule": "17 3 * * *"})
        self.assertEqual(removed, [(5, "v0.3.0"), (7, "a|b\\c\nd")])
        self.assertEqual(self.summary(removed).splitlines(), [
            "| Pull request | Removed milestone |", "| --- | --- |",
            "| #5 | v0.3.0 |", "| #7 | a\\|b\\\\c d |"])
        self.assertEqual(self.summary([]), "No pull request had a milestone.\n")

    def test_pull_request_event_clears_its_milestone(self) -> None:
        api = FakeGitHub({5: {"number": 2}, 6: {"number": 2}}, {})
        self.reconcile(api, REPOSITORY, {"number": 5, "pull_request": {}})
        self.assertEqual(api.patched, [5])
        self.assertEqual(api.milestones(pulls=True), {5: None, 6: {"number": 2}})

    def test_pull_request_without_milestone_is_left_alone(self) -> None:
        api = FakeGitHub({5: None}, {})
        self.reconcile(api, REPOSITORY, {"number": 5, "pull_request": {}})
        self.assertEqual(api.patched, [])

    def test_scan_clears_every_page_and_no_issue(self) -> None:
        milestone = {"number": 4}
        prs = {n: (milestone if n % 40 == 7 else None) for n in range(1, 251)}
        issues = {n: milestone for n in range(251, 261)}
        api = FakeGitHub(prs, issues)
        self.reconcile(api, REPOSITORY, {"schedule": "17 3 * * *"})
        self.assertEqual(api.pages, [1, 2, 3])
        self.assertEqual(api.patched, [n for n in prs if prs[n] is not None])
        self.assertTrue(any(n > 200 for n in api.patched), "the third page was not cleared")
        self.assertTrue(all(value is None for value in api.milestones(pulls=True).values()))
        self.assertEqual(api.milestones(pulls=False), issues)

    def test_issue_number_is_refused(self) -> None:
        api = FakeGitHub({5: {"number": 2}}, {9: {"number": 2}})
        with self.assertRaisesRegex(ValueError, "Refusing to change an issue"):
            self.reconcile(api, REPOSITORY, {"number": 9, "pull_request": {}})
        self.assertEqual(api.patched, [])
        self.assertEqual(api.milestones(pulls=False), {9: {"number": 2}})


if __name__ == "__main__":
    unittest.main()
