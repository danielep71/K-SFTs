# 🧭 Assurance index of v0.3.0

This document gathers, in one place, **what the v0.3.0 milestone assures and
on what evidence**: the scope, the traceability to the CRR, the numerical
fixtures, the tests of formulas, inputs and aggregation, the lifecycle of the
outputs, and the workbook's alignment with the support matrix. For each it
names the issue, the pull requests and commits that delivered it, what was run
in Excel and what only in LibreOffice, and what is **not** validated. It is the
index that
[#176](https://github.com/danielep71/K-SFTs/issues/176) asks for; it asserts
nothing that the linked records do not show, and it lists the open findings,
because a material finding blocks the acceptance of the milestone.

> [!IMPORTANT]
> **Status on 2026-12-06: accepted with the limits below, by my decision of the
> same day.** The milestone is closed; no version, tag or release is made from
> it. Accepted does not mean validated: no rule is validated, every expected
> value is `illustrative`, produced by my own Python reference, and no
> `published` or `independent` case exists
> ([TEST_CASES.md](TEST_CASES.md#completeness-policy)). The lifecycle suite for
> Excel ([#353](https://github.com/danielep71/K-SFTs/pull/353)) was run on
> 2026-12-06 and passed. The calculation is as in the 0.2.0 prototype, with
> the refusals and labels of #248. The one open finding that touches the
> workbook, #351, moved to v1.0.0 by the same decision.

## Contents

- [What each issue assures](#what-each-issue-assures)
- [What was run, and where](#what-was-run-and-where)
- [Open findings](#open-findings)
- [Limits of this evidence](#limits-of-this-evidence)
- [Refreshing the evidence](#refreshing-the-evidence)

<a id="what-each-issue-assures"></a>

## ✅ What each issue assures

| Issue | Assures | Delivered by | Excel | Not validated |
| --- | --- | --- | --- | --- |
| [#172](https://github.com/danielep71/K-SFTs/issues/172) Scope | The supported scope and its decisions: CRR only, five products, collateral as the prototype, E\* and its intermediate amounts supported, risk weight, RWA and own funds illustrative, reporting dates from 2025-01-01, QCCP and BCBS rejected ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md)) | [#250](https://github.com/danielep71/K-SFTs/pull/250), `e3594fd` | None needed: documents only | The decisions are mine, not a validation |
| [#248](https://github.com/danielep71/K-SFTs/issues/248) Workbook alignment | The workbook refuses a BCBS regime, a QCCP netting set and a date before 2025-01-01, and labels the risk weight, RWA and own funds illustrative | [#253](https://github.com/danielep71/K-SFTs/pull/253), `53c4b4e` | My run at `9464a35`: `check_excel_run.py` PASS, and by hand | E\* is the prototype's: unchanged |
| [#220](https://github.com/danielep71/K-SFTs/issues/220) Stopped run | A stopped run reports no run class | [#259](https://github.com/danielep71/K-SFTs/pull/259), `7641d14` | My run at `2c79e16`: PASS, and by hand | None beyond the Excel run's scope |
| [#173](https://github.com/danielep71/K-SFTs/issues/173) Traceability | The 20 rules of the supported scope transcribed from the registered CRR with their pages ([RULES.md](RULES.md)), the 119 parameter rows compared ([PARAMETER_CHECK.md](PARAMETER_CHECK.md): 50 match, 4 differ, 40 not registered, 25 user inputs), 14 differences resolved by decision, Article 285 registered | [#335](https://github.com/danielep71/K-SFTs/pull/335), [#336](https://github.com/danielep71/K-SFTs/pull/336), [#338](https://github.com/danielep71/K-SFTs/pull/338) (`b6b2566`) | My run at `15ce2f3`: PASS, for the corrected VBA comments and template | Rules are implemented, **not validated**; Art. 92 and 114 to 122, CRE20 and RBC20 are not registered |
| [#337](https://github.com/danielep71/K-SFTs/issues/337) Citations | The VBA comments and the template cite what RULES.md shows; none left open | [#338](https://github.com/danielep71/K-SFTs/pull/338) | As #173 | As #173 |
| [#174](https://github.com/danielep71/K-SFTs/issues/174) Fixtures | 19 numerical fixtures (the demo portfolio's 11 netting sets, 8 targeted cases and the three refusals) with expected values from the Python reference only, a runner and a required CI step | [#339](https://github.com/danielep71/K-SFTs/pull/339), `ae90ec0` | No VBA or template change | LibreOffice, not Excel; `illustrative` |
| [#175](https://github.com/danielep71/K-SFTs/issues/175) Tests | 19 more fixtures on the edges of the rules and the regressions of #141 (38 in all), 94 calls of the `SFT_*` functions, 33 workbook scenarios, the reconciliation of every fixture's outputs, one command for all suites | [#345](https://github.com/danielep71/K-SFTs/pull/345), [#346](https://github.com/danielep71/K-SFTs/pull/346), [#347](https://github.com/danielep71/K-SFTs/pull/347), [#350](https://github.com/danielep71/K-SFTs/pull/350) | My run at `15ce2f3` covers the unchanged `src/`; no new run | The Boolean fix of #141 item 4 shows only in Excel (FormulaTest F-18, F-22) |
| [#176](https://github.com/danielep71/K-SFTs/issues/176) Lifecycle | Seven lifecycles in one document (reruns, valid, INCOMPLETE, stopped, raised, damaged header, fewer rows, a text date): no earlier run leaves a row, figure or message behind. In Excel, `TEST_Lifecycle` shows that a run, a validation, a clearing, a failed run and a stopped run leave calculation mode, events and screen updating as they were, and that a rerun gives the same results | [#352](https://github.com/danielep71/K-SFTs/pull/352), `bb12031`; [#357](https://github.com/danielep71/K-SFTs/pull/357), `e6b2dc3`; [#353](https://github.com/danielep71/K-SFTs/pull/353), `8f6ba53` | My run at `f07605f` on 2026-12-06: `TEST_Lifecycle.RunLifecycleTests` PASS (7 cases, 30 assertions, 0 failures, cleanup PASS) and `check_excel_run.py` PASS (compile PASS) | The suite's evidence is copied here, not recorded by `check_excel_run.py`; one host and one build; it runs on the template's inputs only |

<a id="what-was-run-and-where"></a>

## 🧪 What was run, and where

| Suite | Command | Result at the release head of 2026-12-04 | Host |
| --- | --- | --- | --- |
| Gates and tool tests | `python tools/check.py --ci` | 21 PASS | Hosted runner and clean checkouts |
| Numerical fixtures | `python tools/run_fixtures.py` | 38 cases, 462 outputs, all pass | Headless LibreOffice 24.2 |
| Function cases, workbook scenarios, lifecycles, reconciliations | `python tools/run_scenarios.py` | 94 cases, 33 scenarios, 7 lifecycles, 38 reconciliations, all pass | Headless LibreOffice 24.2 |
| Prototype regression | `python tools/lo_regression.py` | 118 figures, 0 differ; 28 of 28 formula tests | Headless LibreOffice 24.2 |
| All of the above | `python tools/run_tests.py` | Exit 0 only if the gates, the fixtures and the scenarios pass; 2 if one could not run | As above |
| Template TestCatalogue and FormulaTest | In Excel, after a run | 107 of 107 and 28 of 28, recorded in the [README](../../README.md) at `134656f`; not recorded again since | Excel 16.0, 64-bit |
| Harness and example suite | `tools/Record-KSFT-ExcelRun.cmd` and `check_excel_run.py` | PASS at `f07605f` (compile PASS; 8 components), after PASS at `15ce2f3` | Excel 16.0 build 20527, 64-bit, Windows 11 25H2 |
| Lifecycle suite | `TEST_Lifecycle.RunLifecycleTests` in the development workbook | `RESULT=PASS; suite=lifecycle; cases=7; assertions=30; failures=0; cleanup=PASS` at `f07605f`, 2026-12-06 | Excel 16.0 build 20527, 64-bit, Windows 11 25H2 |

The Excel runs cover every VBA file and the template of the release head:
their Git blob ids are those of `f07605f` (`TEST_Lifecycle.bas` is
`9b8978f`), and `src/` is unchanged since `15ce2f3`. The files added since
(tools, documents and CI) are not VBA.

**Since 2026-12-04.** The tables above record the v0.3.0 head and are not
rewritten. On `release/1.0.0` the counts have grown with the work of
v1.0.0 (#409): `tools/check.py` has 22 gates; `tests/scenarios/workbook.json`
has 120 workbook scenarios (reconciliation, bank files, FX, input shading
and the new sheets); [PARAMETER_CHECK.md](PARAMETER_CHECK.md) compares 144
rows (63 match, 4 differ, 27 not registered, 50 user inputs) after #371 and
the FX table of #397; and the template's TestCatalogue has 87 tests, whose
result in Excel is not recorded. The required `Repository integrity` check
runs the gates, the 38 fixtures and every scenario on each pull request; at
`ec44717` (#408) it passed.

<a id="open-findings"></a>

## ⚠️ Open findings

| Finding | Where | Effect | Status |
| --- | --- | --- | --- |
| A text in a date cell stops the run with error 13 and no figure, instead of naming the cell | [#351](https://github.com/danielep71/K-SFTs/issues/351) | No wrong figure: the results are withdrawn; the message is unclear | Open, P3, **moved to v1.0.0** on 2026-12-06: the premise was corrected (error 13 is LibreOffice's, not Excel's, #357); the reporting-date cell refuses a typed text; a pasted text stops the run in Excel (seen on 2026-12-06: "Errors 1", Results empty), but the text on Checks and the case of a transaction date are not yet seen. Not a blocker: no wrong figure |
| The total row of a run in which every netting set is withheld shows 0 | [PROTOTYPE.md](PROTOTYPE.md#status) | Disclosed by the status text ("0 of n netting set(s) VALID; n withheld"); the reconciliation asserts it | Kept by my decision of 2026-12-04 |
| No rule is validated | [TEST_CASES.md](TEST_CASES.md#completeness-policy) | Every output is implemented and traced, none validated | By design until a `published` or `independent` case exists |

<a id="limits-of-this-evidence"></a>

## 🔒 Limits of this evidence

- **LibreOffice is not Excel.** The fixtures, scenarios, lifecycles and
  reconciliations run in a headless LibreOffice in VBA compatibility mode.
  The harness unprotects the sheets, because LibreOffice does not honour
  `UserInterfaceOnly` ([tools/README.md](../../tools/README.md#scenarios));
  a Boolean is not numeric there although `IsNumeric` accepts it in Excel.
- **The expected values are mine.** `tests/derivations/sft_reference.py`
  shares no code with the VBA, but it is an implementation of the same
  specification by the same author: agreement shows consistency, not
  correctness.
- **An Excel run validates no calculation.** It shows that the VBA of a commit
  was imported, compiled and run on one host; the calculation is covered by
  the LibreOffice suites.
- **Reaching `main`.** A change counts here once it is in `release/0.3.0`; the
  batches that reached `main` are the integrations #343, #348, #355 and #358
  and the earlier ones listed in the [changelog](../../CHANGELOG.md).

<a id="refreshing-the-evidence"></a>

## 🔄 Refreshing the evidence

1. `python tools/run_tests.py --ci` on a clean checkout: gates, fixtures and
   scenarios.
2. `tools/Record-KSFT-ExcelRun.cmd` on the candidate, and
   `TEST_Lifecycle.RunLifecycleTests` in the same workbook.
3. Update the table above, the counts of *What was run, and where* and the
   open findings, in the same pull request as the change they describe.
