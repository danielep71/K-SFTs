# 🏛️ Repository governance

This document defines how changes to K-SFTs are proposed, reviewed and
integrated. It separates the **intended policy** from the **controls verified
as configured**; a rule written here is not evidence that GitHub enforces it.

## 👤 Ownership and scope

I, **Daniele Penza (@danielep71)**, maintain K-SFTs and decide scope,
priorities, branch strategy, integration and publication. Contributors and
automation work within the scope authorized by me.

This is an independent personal project.

K-SFTs covers counterparty credit risk for securities financing
transactions. *v0.1.0 - Repo setup* prepared the repository infrastructure,
and *v0.2.0 - Prototype setup* added the SFT prototype with the robustness
fixes of its audit (#141), published as the first release, 0.2.0. The
milestone **v0.3.0 - Methodology and numerical assurance** defined and
verified the method and was closed on 2026-12-06, accepted with the limits of
its [assurance index](methodology/ASSURANCE.md), without a release; workbook
packaging belongs to v1.0.0. The project
boundary and architecture are defined in
[REPOSITORY_STRUCTURE.md](REPOSITORY_STRUCTURE.md) ([#2](https://github.com/danielep71/K-SFTs/issues/2)), and the
VBA conventions, supported hosts and import steps in
[VBA_HOUSE_STYLE.md](VBA_HOUSE_STYLE.md) and
[INSTALLATION.md](../INSTALLATION.md) ([#4](https://github.com/danielep71/K-SFTs/issues/4)).

Commits may be authored by me or by bots acting within authorized
repository workflows. Keep author attribution truthful: a bot-authored change
is not recreated under my name only to change its authorship.
Bot-authored pull requests remain subject to the applicable checks and
my review; bot authorship does not authorize automatic merging or
bypass branch rules.

## 🌿 Branches

| Branch | Role |
| --- | --- |
| `main` | Integrated source. Receives the active release branch through a merge commit after my approval. No task branches or task pull requests target it. |
| `release/1.0.0` | **Active integration branch** of the milestone v1.0.0 - First supported release. Base for task branches and target of task and sync pull requests. Created from `main` at `8c6fb1a`, the integration of #363, on 2026-12-06 by my decision. |
| `release/0.3.0` | Integration branch of v0.3.0 - Methodology and numerical assurance, closed on 2026-12-06 without a version, a tag or a release. Created from `main` at `40e15d3`, the commit tagged `v0.2.0`, on 2026-10-30 by my decision ([#228](https://github.com/danielep71/K-SFTs/issues/228)). **Kept** until I decide to delete it; it holds the same tree as `main` (the sync of #364) and no task branch or pull request targets it. |
| `release/0.2.0` | Integration branch of v0.2.0 - Prototype setup, released as `v0.2.0` on 2026-10-30 and closed the same day ([#134](https://github.com/danielep71/K-SFTs/issues/134), [#224](https://github.com/danielep71/K-SFTs/issues/224)). Created from `main` at `3fc2c97` on 2026-10-25; **deleted** on 2026-10-30 by my decision, after its milestone closed ([#232](https://github.com/danielep71/K-SFTs/issues/232)). Its content is kept by `40e15d3` on `main`, tagged `v0.2.0`. |
| `release/0.1.0` | Integration branch of v0.1.0 - Repo setup, whose milestone was certified at `576bb58` and closed on 2026-10-25 ([#13](https://github.com/danielep71/K-SFTs/issues/13)). Created from `main` at `85b2b3b` on 2026-10-23; **deleted** on 2026-10-30 by my decision ([#232](https://github.com/danielep71/K-SFTs/issues/232)). Its certified tree is kept by `3fc2c97` on `main`, the merge commit of #125. |
| Other `release/X.Y.Z` | Opened only by my decision, without a `v` prefix, and deleted only by my decision once its milestone is closed. Do not infer a new target from a version number or from this document. |
| `fix/<issue>-<slug>`, `docs/<slug>`, `test/<slug>` | Short-lived task branches, created from the active release branch and deleted after merge. |
| `traffic-history` | Data-only branch written by the Traffic history workflow ([docs/TRAFFIC.md](TRAFFIC.md)). Unrelated to `main`; never merged, never a task base, never deleted. |

A release branch is an integration branch: its name does not imply that a
release will be published (see [Releases](#-releases)).

## 🔀 Integration

1. Create a task branch from the active release branch, never from `main` or
   GitHub's default branch by assumption.
2. Open a pull request against the active release branch. Link the issue it
   resolves and state what was validated and what was not.
3. Squash-merge once the required checks pass on the current pull request
   head and every review finding is fixed or answered. The squash commit
   subject ends with the pull request number, for example
   `docs: define repository governance (#<PR>)`, and its body ends with the
   issue reference.
4. Integrate the release branch into `main` through a pull request merged with
   a merge commit, only after my approval.
5. After the integration commit passes its checks on `main`, bring the
   release branch level with `main` through a sync pull request from `main`
   into the release branch, merged with a merge commit once its checks pass.
   A sync pull request whose head is the integration's merge commit and
   whose diff is empty needs CI only, no new Codex review
   (see [Review](#-review)). No task pull request merges into the release
   branch between the integration and its sync: the release branch would
   gain a commit that `main` lacks, and the up-to-date rule would then refuse
   both the sync and the next integration. Task pull requests wait, or merge
   before the integration pull request is opened. If one merges in that
   window anyway, merge `main` into a branch cut from the release branch and
   merge that branch into the release branch with a merge commit, through a
   pull request whose diff is empty (CI only). Do not relax a rule to get
   past it ([#50](https://github.com/danielep71/K-SFTs/pull/50)).
6. `main` receives commits only through these integration pull requests. If
   it receives any other commit while the release branch has commits of its
   own, the sync pull request cannot meet the up-to-date rule; stop and
   record my decision before integrating further.

`main` and the release branches change only through pull requests, as the
[protection policy](#-protection-policy) requires. The release branch is
therefore not fast-forwarded by a direct push, and GitHub's *Update branch*
action, which pushes to the head branch, is not used when that branch is
`main` or a release branch. After an integration, the sync merge commit
changes no files: it gives the release branch the integration commit, so the
next release-to-`main` pull request meets the up-to-date rule.

Never rebase, amend or force-push a commit that has been pushed to a shared
branch. History is corrected with new commits.

## 🔎 Review

I am the sole owner and reviewer. GitHub does not allow an author
to approve their own pull request, so the policy requires a pull request but
no approving review. Review evidence consists of:

- **My review** of the final diff and head commit;
- **Codex code review**, which runs on pull requests opened by people;
- **CI**, the required checks on the current pull request revision.

These are separate forms of evidence: a green check is not a review, and a
clean review of an older revision does not cover later pushes.

Codex reviews a pull request when it is opened or marked ready, not after
later pushes. Before merging a pull request whose head changed after review:

1. Record the current head commit SHA.
2. Once any earlier review has finished, post `@codex review` as a new
   top-level conversation comment.
3. Wait until the review shows **Completed** for that head SHA.
4. Fix or explicitly answer every finding and resolve the applicable
   conversations. A further push requires this check again.
5. Record the reviewed SHA and the result (for example *no findings*, or
   the findings and how each was settled) in the pull request as text. A
   link is only a pointer: the Codex summary is one comment edited in
   place, so it later describes another commit or review.

Codex does not review bot-authored pull requests; for those, my
review of the final diff and head SHA is the only review. Do not claim Codex
coverage when it was skipped. If review fails or is unavailable, leave the
pull request open and record the blocker.

**Sync pull requests.** A sync pull request from `main` into the release
branch (Integration, step 5) needs no new Codex review when all three hold:

1. its head is the integration's merge commit;
2. its diff against the release branch is empty (`git diff` between the
   release branch and the head shows nothing); and
3. the integration pull request's final-head review covered the same tree,
   the release branch head that the integration merged.

It then only adds the integration commit, whose content was reviewed there.
It needs CI only: `Repository integrity` must pass on its head. Its record
gives the head SHA and the empty diff, and names the integration's reviewed
SHA and review link instead of a new review. A Codex review that starts on its
own when the pull request opens is not waited for; if it has finished, its
result is recorded too. A sync pull request that changes any file, or whose
head is another commit, is reviewed like any other pull request, Codex
included.

## 🔐 Protection policy

### Intended rules

Applies to `main` and every `release/**` branch:

| Rule | Policy |
| --- | --- |
| Pull request required | Yes; 0 approving reviews (sole owner). |
| Required status check | `Repository integrity`, the job of `.github/workflows/repository-integrity.yml` ([#5](https://github.com/danielep71/K-SFTs/issues/5)). |
| Branch up to date before merge | Required. |
| Conversations resolved before merge | Required. |
| Force pushes | Blocked. |
| Deletion | Blocked. |
| Bypass | None. |

`traffic-history` is written directly by automation and has its own rules:
deletion and force pushes blocked, no pull request or status check required,
no bypass ([docs/TRAFFIC.md](TRAFFIC.md), *Branch protection*).

A required check must report on every pull request into a protected branch.
`Repository integrity` reports on every pull request, whatever its base, so a
stacked pull request based on a task branch is checked before it is
retargeted.
Path-filtered workflows, such as the label workflows, must not be the only
required checks, or unrelated pull requests cannot merge.

### Configured controls

The dated settings, evidence, historical snapshots and unverified controls are
maintained in [REPOSITORY_SETTINGS_EVIDENCE.md](REPOSITORY_SETTINGS_EVIDENCE.md).
The portable non-default settings reference is
[REPOSITORY_SETTINGS.md](REPOSITORY_SETTINGS.md). GitHub's live settings
remain authoritative. Intended working rules remain above; demonstrated
enforcement remains below.

<a id="demonstrated-enforcement"></a>

### Demonstrated enforcement

Recorded on **2026-10-24** for
[#12](https://github.com/danielep71/K-SFTs/issues/12). Each row is a merge
GitHub refused, or a rule shown to hold, on a real pull request.

| Rule | Evidence |
| --- | --- |
| A failing required check blocks the merge | Controlled exercise [#79](https://github.com/danielep71/K-SFTs/pull/79) into `release/0.1.0`. Head `62c4518` added `tests/modules/TEST_DefectProbe.bas`, whose line 13 ends in trailing white space. Run [40102906705](https://github.com/danielep71/K-SFTs/actions/runs/40102906705) checked test merge `49a8403`, and `vba-source` failed with `tests/modules/TEST_DefectProbe.bas:13: trailing white space`. A squash merge pinned to that head was refused: *405 Repository rule violations found. Required status check "Repository integrity" is failing.* Correction `607a848` removed the module, and run [40103030691](https://github.com/danielep71/K-SFTs/actions/runs/40103030691) passed on test merge `808e576`. The pull request was squash-merged, so the defective revision never reached an integration branch. |
| A green check is not permission to merge | Sync [#49](https://github.com/danielep71/K-SFTs/pull/49) had an empty diff and a passing check, but was refused with *405 Base branch was modified* because the release branch had moved. [#29](https://github.com/danielep71/K-SFTs/pull/29), whose base had moved, was refused with *Required status check "Repository integrity" is expected*. |
| Only the allowed merge methods | While merge commits were not allowed on `release/**`, the merge of [#31](https://github.com/danielep71/K-SFTs/pull/31) was refused with HTTP 405. |

**What a pull request run checks.**

- **The candidate.** A run checks GitHub's test merge of the head into the
  current base, not the head alone. The run name carries the SHA of that test
  merge. The *Verify candidate identity* step fails the job if the checked-out
  commit differs from it.
- **The whole change.** Each gate reads every file in its scope in that
  commit, not only the changed files, and the workflow has no path or
  branch filter on pull requests, so every pull request is checked. Files outside every gate's scope, such as
  most Markdown documents, are checked by review only. The up-to-date rule
  makes the checked tree the tree that merges.
- **Not each commit.** Intermediate commits are not checked one by one. A
  squash merge lands only the checked tree.

**Not demonstrated.** These are verified by read-back only: the
resolved-conversation rule, the blocks on deletion and force pushes, the tag
ruleset, and every rule of the `main` ruleset, which has the same required
check but was not exercised with a failing one.

### Accepted limitations

- The sole owner cannot approve their own pull requests, so no approving
  review is required. My review, Codex review and CI above take
  its place.
- Live label reconciliation runs only from `main`: on pushes to `main` that
  change label files, and on manual dispatch on `main` (a dispatch on any
  other branch skips it). Label changes merged into a release branch take
  effect after integration into `main`. With `prune` enabled, reconciliation
  deletes a live label outside the catalogue, but never one still in use:
  before any change it asks GitHub whether an issue or pull request, open or
  closed, carries each label planned for deletion (a name with a comma, which
  GitHub's label filter cannot express, by reading every issue and pull
  request). If one does, or its use cannot be determined (a malformed answer,
  or a read cut short at its page limit), the run fails and changes nothing,
  naming up to ten users per label; add the label to the catalogue or remove
  it from every issue and pull request first. A `--dry-run` reconcile lists
  the same blocked deletions in its plan and succeeds.
- Run logs and report artifacts expire: the artifacts after 30 days, the logs
  after the repository's Actions retention period. The decisive lines of the
  enforcement evidence are therefore copied into
  [Demonstrated enforcement](#demonstrated-enforcement) and
  [#12](https://github.com/danielep71/K-SFTs/issues/12).
- A merge refusal can only be shown by attempting the merge. A rule that has
  not been triggered on a real pull request is recorded as verified, not as
  enforced.

Update [the evidence snapshot](REPOSITORY_SETTINGS_EVIDENCE.md), with its date and
evidence, whenever a control is configured, verified or changed.

<a id="issues"></a>

## 🗂️ Issues

Open issues with a form: **Bug report**, **Enhancement** or **Documentation**
([.github/ISSUE_TEMPLATE](../.github/ISSUE_TEMPLATE)); blank issues are
disabled. Each form asks for the scope, the reproduction or requested
behavior, checkable acceptance criteria, the validation evidence required,
the planned start date, the target end date and the dependency status; the
Bug report also offers an
optional *Evidence, workaround or recovery* field and the Enhancement form an
optional *Alternatives considered* field. Pull requests follow
[.github/PULL_REQUEST_TEMPLATE.md](../.github/PULL_REQUEST_TEMPLATE.md).

Every issue has:

- the assignee **danielep71**;
- exactly one priority, `P1`, `P2` or `P3`, and the appropriate type labels
  from [.github/labels.json](../.github/labels.json), as the tables below
  explain;
- the milestone of the work it belongs to, which is open and has a due date;
- a planned start date, a real calendar date written `YYYY-MM-DD` (Europe/Rome)
  and not after its target completion date. The line
  `Planned start: **YYYY-MM-DD**` of the issue's *Schedule* section states it;
  without that line, the form's *Planned start date* field does;
- a target completion date, a real calendar date written `YYYY-MM-DD` and not
  after its milestone's due date (it may equal it). The line
  `Target completion: **YYYY-MM-DD**` of the issue's *Schedule* section states
  it; without that line, the form's *Target end date* field does. The lines
  take precedence, so update them, not the form fields, when the plan changes,
  and state each date once: a second line with a different date is a conflict.

Milestones belong only to issues, so milestone progress counts tasks rather
than counting their implementation pull requests again. All pull requests
(task, integration, sync and bot-authored) have **no milestone** and keep the
labels appropriate to the work they deliver.

Task pull requests link the issues they resolve; integration and sync pull
requests reference the issues and preceding pull requests they carry. Bot
pull requests are linked to an existing relevant issue or a new tracking issue
during triage. Assign the milestone to that issue, never to the pull request.

The workflow *Keep milestones issue-only*
([.github/workflows/pr-milestones.yml](../.github/workflows/pr-milestones.yml))
removes a milestone set on a pull request: when a pull request is opened,
reopened, edited or given a milestone, and on a daily scan of every pull
request, closed and merged ones included. It runs on `pull_request`, which
gives a pull request from a fork a read-only token: the milestone of such a
pull request is removed by the daily scan, not by the event. It runs only its
own inline code, as committed on the pull request's merge commit for pull
request events of this repository and on the default branch for the
schedule, a push and a manual run, and never checks out a pull request's
contents. Its only permission is `pull-requests: write`, and it
refuses to change an issue. After each removal it reads the pull request back
and fails if the milestone is still set, and its job summary lists each pull
request and the title of the milestone removed. `tools/check.py` (gate `workflow-invariants`)
fails if its events, permissions or code change shape.

### Priorities

| Priority | Use |
| --- | --- |
| `P1` | **Confirmed calculation bug**: wrong results for valid inputs (reserved for this case), always with `bug`. Never for setup, documentation or tooling work. |
| `P2` | Material correctness, robustness or maintainability defect. Default of the Bug report form. |
| `P3` | Non-blocking quality, testing, documentation or setup work. Default of the Enhancement and Documentation forms. |

A form sets its default priority; triage confirms or changes it. Raise a bug
to `P1` only once the calculation defect is confirmed, and only with the `bug`
label.

### Types

An issue or pull request carries every type that describes its work.

| Label | Use |
| --- | --- |
| `bug` | A confirmed defect in behavior, correctness, error handling or a documented contract. The Bug report form sets it. |
| `enhancement` | A new capability or a meaningful improvement to supported behavior. The Enhancement form sets it. |
| `documentation` | Documentation for users or for repository maintenance. The Documentation form sets it. |
| `behavior-change` | Work that changes externally observable behavior, such as calculated results or the layout of inputs and outputs. |
| `refactor` | Internal restructuring that preserves supported behavior; if supported behavior changes, use `behavior-change` instead. |
| `tests` | Regression coverage, test harnesses, fixtures or manual validation. |
| `ci` | Workflows, automated checks, and dependency updates, including every Dependabot pull request. Release certification belongs to `release`. |
| `repository` | Repository structure, governance, metadata, tooling or maintenance. |
| `release` | Release preparation, certification, evidence, packaging or publication, including integration and sync pull requests. |
| `security` | Security boundaries, supply chain or hardening. Never for an undisclosed vulnerability: report it privately, as [SECURITY.md](../SECURITY.md) says. |

### Status and triage

| Label | Use |
| --- | --- |
| `question` | I need information, or need to make a decision, before the work can go on. |
| `help wanted` | I welcome external investigation, implementation, validation or review. |
| `good first issue` | A well-scoped task suitable for a first contribution. |
| `duplicate` | Another issue or pull request already covers the work: close this one and link the one that covers it. |
| `invalid` | Close it: the report is incomplete, unsupported or not actionable as submitted. |
| `wontfix` | Close it: I have decided not to implement or continue the work. |

`python tools/check.py` fails when a label of the catalogue is not explained
exactly once in these tables, the priority table and the dependency status
table below.

### Dependency status

`blocked` is the only dependency status label. Ready issues carry no status
label.

| Label | Use |
| --- | --- |
| `blocked` | A named, unresolved prerequisite prevents the work from starting. |

- Name every blocker in the issue's *Dependencies and blocking status*
  section, as an issue link (`#12`) or on a line starting
  `External condition:`. Write `None` when nothing blocks the work.
- Add `blocked` when a named prerequisite is unresolved, and remove it when
  all of them are resolved or I explicitly resolve the
  dependency. When an issue closes, review the issues that name it.

### Triage

Issue forms cannot set a milestone or enforce the rules above, so the
read-only **Issue triage** workflow
([.github/workflows/issue-triage.yml](../.github/workflows/issue-triage.yml))
audits every open issue whenever an issue is opened, edited, closed,
reopened, labelled, assigned or given a milestone, whenever a milestone is
created, edited, opened, closed or deleted (so a changed due date or a closed
milestone re-audits the open issues), and on manual dispatch. Issue and
milestone events run the workflow from the default branch. It fails, and
GitHub notifies me, when an open issue:

- is not assigned to danielep71, has no milestone, or does not have exactly
  one priority;
- is in a closed milestone (rule `milestone-closed`) or in one without a due
  date (`milestone-due-missing`);
- states no planned start date (`start-date-missing`), states one that is not
  a real `YYYY-MM-DD` calendar date (`start-date-invalid`), or states one
  after its target completion date (`start-date-after-target`);
- states no target completion date (`target-date-missing`), states one that
  is not a real `YYYY-MM-DD` calendar date, such as `2026-02-30`
  (`target-date-invalid`), or states one after the date of its milestone's
  due date (`target-date-after-due`; a target on the due date passes);
- has two *Schedule* lines `Planned start` or `Target completion` with
  different dates (`start-date-conflict`, `target-date-conflict`);
- has `P1` without `bug`;
- carries a label that is not in the catalogue;
- has no dependency section, an empty one or one that says only
  `_No response_` (`dependencies-empty`), or names a number that is neither
  an issue nor a pull request (a named pull request is a reference, never a
  prerequisite);
- belongs to a cycle of two or more open issues whose dependency sections
  name each other, directly or through others (`dependency-cycle`; closed
  issues and pull requests never close a cycle);
- is `blocked` without an open prerequisite or external condition, or names
  an open prerequisite or external condition without being `blocked`.

The workflow never changes an issue: it does not assign, label or set a
milestone. On each new issue, and whenever the audit fails, I:

1. set the milestone of the work the issue belongs to, an open one;
2. confirm or change the priority;
3. set or correct the planned start and target completion dates in the
   *Schedule* section;
4. add or remove `blocked` as the dependency section requires;
5. re-run the workflow, or make the next issue change, and check that it
   passes.

The same rules run locally with
`python tools/check_issues.py --repository danielep71/K-SFTs` and a
`GITHUB_TOKEN`; `python tools/check.py` checks the forms and the label
catalogue offline.

### Closure

Close an issue as completed only when its acceptance criteria are met by
linked evidence. Check an acceptance box only when the linked evidence
demonstrates it. When the issue is closed, its body gains a **Resolution**
section with:

- links to the change (pull request and commit);
- the checks actually run, with their results;
- what was not validated, and any accepted limitation.

Close for another reason (duplicate, not planned, superseded) only with an
explicit explanation. Record material scope or policy decisions in the issue,
pull request or commit description.

## 📦 Releases

Versions follow Semantic Versioning; the changelog and its rules are in
[CHANGELOG.md](../CHANGELOG.md) and the procedure for preparing and
publishing a version is in [RELEASING.md](../RELEASING.md). The first
release is 0.2.0, tagged `v0.2.0`. Closing a milestone or integrating a
release branch into `main` does not publish a release: preparation and
publication each happen only on my explicit decision.

## 🔐 Security and licensing

Never include tokens, credentials or confidential client data in issues,
examples or commits. Report suspected vulnerabilities privately as
[SECURITY.md](../SECURITY.md) describes; it also records the security features
in use.

The repository is licensed under the Mozilla Public License 2.0
([LICENSE](../LICENSE)). [NOTICE.md](../NOTICE.md) holds the copyright notice
and the provenance register of files adapted from other repositories: add an
entry in the change that adapts a file.
