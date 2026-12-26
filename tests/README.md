# 🧪 Tests

Verification source, synthetic fixtures and expected results. The numerical
cases are the 38 `illustrative-*` fixtures of `fixtures/`, each with its
expected results in `expected/`: the 11 netting sets of the 0.2.0 prototype's
demo portfolio, one fixture each, eight more aimed at the acceptance
criteria of [#174](https://github.com/danielep71/K-SFTs/issues/174), and
nineteen on the edges of the rules and the regressions of #141
([#175](https://github.com/danielep71/K-SFTs/issues/175)). Every
expected value is class `illustrative`: my own Python reference computed it,
and no case validates a rule. The prototype's demo expected values in
`derivations/prototype/` stay for the template's TestCatalogue and
`tools/lo_regression.py`. The format, the input keys and the tolerances are in
[TEST_CASES.md](../docs/methodology/TEST_CASES.md); the open methodology
decisions are in [docs/REPOSITORY_STRUCTURE.md](../docs/REPOSITORY_STRUCTURE.md).
The repository tooling has its own tests in [tools/](../tools/README.md).

| Location | Holds |
| --- | --- |
| `modules/` | VBA test modules: the harness `TEST_Harness` and the neutral example suite `TEST_Examples`, the lifecycle suite `TEST_Lifecycle` (application state and results of the workbook's operations, Excel only), the button suite `TEST_Buttons` (that no sheet has a Help button, the command buttons of the template and the click of each, the navigation bar and the maps of the Ribbon, Excel only); the case runner and the SFT suites come with the methodology of record; the prototype's tests are the template's TestCatalogue and FormulaTest sheets |
| `fixtures/` | Synthetic inputs: transactions, collateral, netting sets |
| `scenarios/` | `functions.json`: calls of the eight `SFT_*` functions with VBA arguments and the outcome each must have; `workbook.json`: a fixture damaged by one step and what the engine must then do; `lifecycle.json`: one document run several times with the inputs changed between the runs, compared with the earlier runs and with a fresh run; run by `tools/run_scenarios.py` |
| `bankfiles/` | Synthetic bank files (CSV and text, in several delimiters, encodings and line endings, valid and broken) that the `load_bank` steps of `scenarios/workbook.json` load into the bank sheets; stored byte for byte (`.gitattributes`), the contract they test is [BANK_FILES.md](../docs/methodology/BANK_FILES.md) |
| `expected/` | Expected results, each with its provenance |
| `derivations/` | Python reference derivations that compute expected results from the documented method; evidence for tests, never shipped. `sft_reference.py` and its data in `derivations/prototype/` give the expected values of the 0.2.0 prototype's demo portfolio and, in fixture mode, write `expected/` from `fixtures/` |

The fixture schema, tolerances, reference classes and completeness rules are
defined in [docs/methodology/TEST_CASES.md](../docs/methodology/TEST_CASES.md)
and checked by `python tools/check.py` (gates `test-cases` and
`fixture-expected`).

<a id="numerical-fixtures"></a>

## 🔢 Numerical fixtures

| Command | Does | Needs |
| --- | --- | --- |
| `python tools/run_fixtures.py` | Loads each fixture into the template's input sheets in a headless LibreOffice, runs the exported VBA engine, and compares every expected output with its tolerance. Writes `test-results/fixture-run.json`; exits 0 only if every output of every case passes | LibreOffice, its Python UNO bridge, openpyxl |
| `python tests/derivations/sft_reference.py --check` | Fails if an expected file differs from what the reference writes from its fixture (gate `fixture-expected`) | Python |
| `python tests/derivations/sft_reference.py --write-expected` | Rewrites `expected/` from `fixtures/`; review the diff | Python |
| `python tests/derivations/sft_reference.py --fixtures` | Prints the reference's result for every fixture | Python |

The runner is a CI step of `Repository integrity` (an Ubuntu LibreOffice and
the system Python). It is not Excel evidence, and an `illustrative` pass shows
that the engine and my reference agree, not that either is right. An expected
value is never copied from a workbook: it comes from the reference, which
shares no code with the VBA; to change one, change the fixture or the
reference and write the files again. How the report is built and the keys of
a fixture are in
[TEST_CASES.md](../docs/methodology/TEST_CASES.md#running-the-cases).

- Fixtures are **synthetic**. Never commit real transactions, counterparties,
  collateral or portfolios ([SECURITY.md](../SECURITY.md)).
- Derivative SA-CCR examples, factors or thresholds are not SFT references and
  are never reused as expected values.
- Test modules call the facade or the core directly; they never enter the
  production import set.

<a id="running-everything"></a>

## ▶️ Running everything

`python tools/run_tests.py` runs the static gates, the numerical fixtures and
the function cases, workbook scenarios and reconciliations, and exits 0 only
if all three passed (1: one failed; 2: one could not run, which is not a
pass). It does not run the VBA suites below, which need Excel. Details and
options: [tools/README.md](../tools/README.md#run-tests).

<a id="vba-harness"></a>

## 🧰 VBA harness

`TEST_Harness` runs one suite at a time. A suite calls `BeginRun` with its
name, its mode (`NORMAL` or a deliberate failure mode) and its expected case
and assertion counts, `BeginCase` with a lower-case kebab-case identifier for
each case, the assertions, and `EndRun` with the error that escaped its
runner (0 and empty strings for none). Each case has its own error handler
that calls `RecordCaseError`, so that one failing case does not stop the
others.

| Assertion | Passes when |
| --- | --- |
| `AssertEqualDouble` | `Actual = Expected` exactly; only for results exact in binary |
| `AssertNear` | The difference is at most `max(absolute, relative × abs(Expected))`, both tolerances stated, as in [TEST_CASES.md](../docs/methodology/TEST_CASES.md#tolerance) |
| `AssertEqualText` | The texts are equal, compared binary |
| `AssertTrue` | The condition the suite evaluated is true |
| `AssertErrorValue` | The value is the given worksheet error, such as `#VALUE!` |
| `AssertRaised` | The `Err.Number` captured after the call is the expected one (0: nothing raised) |

A run passes only when every assertion passed, no unexpected error occurred,
exactly the expected cases and assertions ran, and Excel's `Calculation`,
`DisplayAlerts`, `EnableEvents` and `ScreenUpdating` are as they were at the
start. A skipped or extra case or assertion makes the run `INCOMPLETE`,
which is a failure. The harness never changes those settings itself; a
procedure that does restores them, as `RunExampleOperation` in
`TEST_Examples` shows ([cleanup pattern](../docs/VBA_HOUSE_STYLE.md#operation-and-cleanup)).
How to run it is in [INSTALLATION.md](../INSTALLATION.md#running-the-harness).

<a id="log-format"></a>

### Log format

One record per line, `KEY=value`, with further fields separated by `; `.
`RUN` and `ENVIRONMENT` come first; `CASE`, `ASSERT`, `ERROR` and `FAILURE`
follow as the run reaches them; the summary records come last, in the order
of the table:

| Record | Fields |
| --- | --- |
| `RUN=<suite>` | `mode` (`NORMAL` or a deliberate failure mode), `expected_cases`, `expected_assertions`, `started` |
| `ENVIRONMENT=` | `host`, `version`, `build` (Excel's build number), `os`, `office` (`64-bit` or `32-bit`), `runtime` (`VBA7` or `VBA6`) |
| `CASE=<case-id>` | One per case, in run order |
| `ASSERT=<case-id>/<name>` | `status` (`PASS` or `FAIL`); on failure, the assertion's detail: the expected and actual values (and the tolerances, for `AssertNear`), or the suite's text for `AssertTrue` |
| `FAILURE=<id>` | One per failure: an assertion, `<case-id>.unexpected-error`, `runner.unexpected-error`, `harness.case-id`, `harness.no-case` or `harness.completeness`, with its detail |
| `ERROR=<case-id>` or `ERROR=run` | `number`, `source`, `description` of an unexpected error |
| `CASES=<n>`, `ASSERTIONS=<n>` | `expected` |
| `FAILURES=<n>` | `errors` |
| `PRIMARY_FAILURE=<id>` | The first failure of the run, when there is one |
| `CLEANUP=PASS` or `FAIL` | `detail`: the settings compared, those that changed, or why they could not be compared |
| `RECOVERY=NONE` or `REQUIRED` | `reason`, `action`, when required |
| `RESULT=PASS` or `FAIL` | `suite`; `operation`, what ran: `PASS`, `FAIL` (an assertion or a case identifier failed) or `ERROR` (an unexpected error); `completeness` (`COMPLETE` or `INCOMPLETE`); `cases`, `assertions`, `failures`; `cleanup`; `recovery` |

`RESULT` is the last record of every run that started. A refused start
writes a `RESULT=FAIL` with `operation=NOT_RUN` and `cleanup=NOT_RUN`,
followed by a `RECOVERY=REQUIRED` record, both appended to the log kept from
the previous run; `ResetTests` writes `RESET=DONE`. Case identifiers and
assertion names are fixed in the suite's source, so two logs of the same
commit can be compared line by line, apart from `started` and `ENVIRONMENT`.
