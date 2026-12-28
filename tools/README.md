# 🧰 Repository tooling

`check.py` is the single entry point for the repository's checks. The same
command runs locally and in the `Repository integrity` workflow. It checks the
repository tooling, the label and issue-form configuration, the workflows and
the links within the documentation. It also checks the format of the
numerical test-case files and, statically, the exported VBA source. It never compiles or runs VBA in Excel and never
validates an SFT calculation ([VBA static checks](#vba-static-checks)).

## ▶️ Running the checks

Requirements: Git, Python 3.12 or later and Node.js 22 on `PATH`, plus the
quality tools below. `check.py` itself needs only the standard library;
`check_workflows.py` needs PyYAML. The
step-by-step setup is in
[INSTALLATION.md](../INSTALLATION.md#developer-setup).

```sh
python tools/check.py
```

| Mode | Behaviour |
| --- | --- |
| *(default)* | Runs every gate. A gate whose tool is missing is **NOT RUN** and fails the run. |
| `--allow-missing` | Reports missing tools as **NOT RUN** and exits 0 with status **INCOMPLETE**. An incomplete run is never a pass; use it only to iterate locally. |
| `--ci` | Requires every tool and a clean checkout (no modified or untracked files), before the gates and again after them, so a gate that leaves a file behind fails the run. Used by the workflow. |

Exit code 0 means PASS (or INCOMPLETE with `--allow-missing`); 1 means a gate
failed, a tool was missing, or `--ci` found a dirty tree.

Reports go to the ignored `test-results/` directory:
`repository-integrity.json` and `repository-integrity.md` record the candidate
commit, the mode, whether the tree was dirty, each gate's result and the tool
versions; each gate also writes `<gate>.log`.

## ✅ Gates

| Gate | Checks |
| --- | --- |
| `tool-tests` | Unit tests of the tooling (`tools/test_*.py`), including this runner's status, report and missing-tool rules. |
| `labels-sync-self-test` | The label synchronizer's validation and reconciliation fixtures, including the pruning guard against a fake GitHub (a label on an open issue, only on a closed pull request or, with a comma in its name, found by a literal scan of every issue and pull request is never deleted, and up to ten of its users are named; a malformed or truncated scan refuses; nothing is changed when the guard fails; an unused extra label, with or without a comma, is deleted; a dry run prints the full plan with each blocked deletion marked, changes nothing and succeeds) and the summary's code spans for values with backticks, pipes and line breaks. |
| `labels-manifest` | `.github/labels.json` is valid. |
| `labels-drift-self-test` | The read-only drift detector's fixtures, including summary values with backticks, pipes and line breaks. |
| `issue-config` | The issue forms set the assignee and exactly their default priority (bug `P2`, enhancement and documentation `P3`), use only catalogue labels and have a dependencies field and required planned start and target end date fields; blank issues are disabled; `blocked` is the catalogue's only dependency status label (`check_issues.py --check-config`). |
| `test-cases` | The numerical test-case files under `tests/fixtures/` and `tests/expected/` follow [docs/methodology/TEST_CASES.md](../docs/methodology/TEST_CASES.md): envelopes, identifiers and references, unit suffixes, output forms, rule IDs, the regime and calculation date against the version applicability table, reference classes, register sources and tolerances (`check_test_cases.py`). Format only: no value is computed or compared. An `invalid` case may be dated before the earliest registered version, so that it can show the refusal of a reporting date before 2025-01-01; every other category and every date after a version's end is still rejected. |
| `fixture-expected` | Each expected file under `tests/expected/` is exactly what `tests/derivations/sft_reference.py --check` writes from its fixture, and none is missing or without a fixture: an expected value is changed only by changing the reference or the fixture. Python only; no engine is run. |
| `changelog` | `CHANGELOG.md` follows its [date and version rules](../CHANGELOG.md#date-and-version-rules): `## [Unreleased]` first, release headings `## [X.Y.Z] - YYYY-MM-DD` with real dates, newest first by version and date, a link reference for each, a release's pointing to its tag; `VERSION` absent before the first dated release, then equal to the newest one (`check_changelog.py`). Nothing is tagged or published. |
| `links` | Every relative link and image of the Markdown files that Git tracks, outside code, points to a tracked, non-empty file or a tracked directory inside the repository, and every fragment on a Markdown target matches a GitHub heading slug or an `<a id>` or `<a name>` anchor of that file, and no link uses plain `http:` (`check_links.py`); see [Documentation links](#documentation-links). Offline: external URLs are left to the [weekly check](#external-links). |
| `vba-source` | VBA components only in their homes, named with their role's prefix, `VB_Name` equal to the file name; ASCII only; `Option Explicit`, and `Option Private Module` in `src/core/` and `tests/modules/`; no `Option Base 1`, tab, trailing white space or unclosed string literal; each form beside its `.frx`; stored with LF and checked out with CRLF; no committed workbook (`check_vba_source.py`). |
| `vba-conditionals` | Every `#If` block evaluates in each modeled host; a project `#Const`, an unknown symbol or an unbalanced block fails; a `Declare` reachable under VBA7 is `PtrSafe` (`check_vba_conditionals.py`). |
| `vba-jumps` | Every `GoTo`, `GoSub` and `Resume` target is a label of the same procedure, labels are unique per procedure and every procedure is closed, in each modeled host (`check_vba_jumps.py`). |
| `vba-manifest` | `tools/vba-projects.json` lists every tracked component of each workbook, once and in sorted order: the document modules of `src/workbook/`, the other `src/` components for production, and those plus `tests/modules/` for development; examples never (`check_vba_manifest.py`). |
| `input-rules` | The input sheets of the template hold the shading rules of `tools/input_rules.py` and no other conditional format, each citing a message the engine writes; every input column the engine reads, and every parameter, has a validation with an input message, and one with a closed list or a domain an error message; no formula is longer than 255 characters; no conditional format of any sheet refers to another sheet or holds an array constant, which keep Excel from opening the workbook, and the workbook names `FX_Codes` and `NettingSet_IDs` the rules read through refer to their tables (`check_input_rules.py`, #372). |
| `check-codes` | Every call that writes a line on Checks (`LogMsg`, `LegError`, `LegNote`, `NsError`, `Deviation`, or a `CK_CODE` cell) names a code as a literal, with `PROC_NAME` as its origin; only the wrappers of `CORE_Engine` pass on the code they receive; every code is listed once in `docs/CHECK_CODES.md` with the severity it is raised with, and every listed code is raised; Checks has eight columns, Code, Field and Origin in 6 to 8 (`check_codes.py`, #373). |
| `sheet-layout` | Every sheet of the template follows the layout standard of [docs/LAYOUT.md](../docs/LAYOUT.md) and `tools/sheet-layout.json`: order, tab colour, columns A and B, frozen panes, zoom, gridlines, font, header rows, printing, protection (a sheet with a filter allows filtering when protected) and validation messages; the Cover by its own page rules and its content against `cover_sheet.py` (`check_sheet_layout.py`). |
| `vba-public-api` | Every procedure, and every module-level declaration that VBA would otherwise make public (`Enum`, `Type`, `Event`, `Declare`), states its visibility; the public declarations of `src/modules/` and [docs/PUBLIC_API.txt](../docs/PUBLIC_API.txt) match one to one with their signatures; no public name collides (`check_vba_public_api.py`). |
| `vba-core` | No component of `src/core/` names an Excel object (`Worksheet`, `Range`, `ThisWorkbook`, `Application`...), a member only a Range has (`.Value2`, `.Offset`...) or an Excel constant, or calls a component or Public procedure of `src/workbook/` or `src/modules/`: the core never touches Excel and never calls its hosts (#249) (`check_vba_core.py`). |
| `ruff` | Lint of `tools/` with the rules in `pyproject.toml`. |
| `ruff-complexity-probe` | The complexity ceiling is active: a synthetic complexity-15 function passes and one at 16 is rejected. |
| `mypy` | `mypy --strict` with `warn_unreachable` over `tools/`, tests included. |
| `mypy-strict-probe` | Strict mode and `warn_unreachable` are active: an annotated function passes, while the same function without annotations, and a statement made unreachable by an `isinstance` check, are rejected. |
| `actionlint` | Syntax, expressions and shell scripts (through shellcheck, when installed) of every workflow. |
| `workflow-invariants` | The security and governance invariants of `.github/workflows/*.yml` and `.github/dependabot.yml`, read with PyYAML (`check_workflows.py`), among them that the required job runs `tools/run_fixtures.py` once, without `if` or `continue-on-error`; see [Workflow invariants](#workflow-invariants). |

The label gates run on every pull request here, although the label workflows
run on a pull request only when it changes label files. Live label
reconciliation and drift detection stay in those workflows. Pruning never
deletes a label still in use: reconciliation first checks every label planned
for deletion against issues and pull requests in every state, and fails with
nothing changed if one is in use or cannot be queried reliably.

## 🧪 Prototype scripts

Not gates of `tools/check.py`:

| Script | Does |
| --- | --- |
| `build_template.py` | Writes `src/workbook/SFT_Template.xlsx` from `tests/derivations/prototype/`; needs `xlsxwriter` |
| `navigation_bar.py` | Draws the sheet navigation bar (column A) and its hide/show triangle into the template, which `build_template.py` calls; run alone, it checks that every sheet of the committed template holds both blocks and both triangles and that `M_Main` names them as drawn. Checked by `test_navigation_bar.py`, a gate of `tool-tests` |
| `cover_sheet.py` | Writes the Cover, the first sheet of the template, which `build_template.py` calls: the macro notice, the version label, the key facts as formulas, the links, the Entity and Classification cells and the mosaic of `cover-mosaic.txt`, the owner's cover design taken cell by cell (#423, #428); its `problems` checks the committed Cover, the mosaic cell by cell included, within the `sheet-layout` gate |
| `ribbon_icons.py` | Draws the PNG icons of the K-SFTs Ribbon tab into `src/workbook/ribbon-icons` (`--write`, needs Pillow), or checks that every icon `customUI14.xml` names exists and none is left over |
| `input_rules.py` | The shading rules of the input sheets (a formula per column, the Checks message it matches) and the input columns that need a validation (#372); `build_template.py` writes them, `check_input_rules.py` and `run_scenarios.py` read them |
| `check_input_rules.py` | Checks the template against `input_rules.py`: the shading rules and their format, the messages they cite, the validations of every input column and parameter, the length of the formulas, the formulas Excel would not open, the workbook names the rules use. Gate `input-rules`; tested by `test_check_input_rules.py` |
| `check_codes.py` | Checks the codes of the Checks lines against `docs/CHECK_CODES.md`: a literal code and `PROC_NAME` on every call, each code listed once with its severity, no listed code unused, the Checks layout of `CORE_Config`. Gate `check-codes`; tested by `test_check_codes.py` |
| `check_sheet_layout.py` | Checks the template against the layout standard of [docs/LAYOUT.md](../docs/LAYOUT.md), whose measurable part is `sheet-layout.json`: sheet order, tab colours, columns A and B, frozen panes, zoom, gridlines, font, header rows, printing, protection and validation messages. Gate `sheet-layout`; tested by `test_check_sheet_layout.py` |
| `ribbon_template.py` | Embeds the Ribbon source and its icons in the template as the `customUI` part, which `build_template.py` calls; run alone, it checks that the committed template holds exactly them. Checked, with the contract of [docs/RIBBON.md](../docs/RIBBON.md), by `test_ribbon_template.py` and `test_ribbon_contract.py`, gates of `tool-tests` |
| `lo_regression.py` | Runs the exported VBA headless in LibreOffice (VBA compatibility mode), compares Results with the derivation and runs the `SFT_*` unit tests. Not Excel evidence; its harness-only shims are listed in its docstring |
| `run_fixtures.py` | Runs every numerical fixture of `tests/fixtures/` through the same LibreOffice harness (it imports `lo_regression.py`) and compares each output of `tests/expected/` with its tolerance; writes `test-results/fixture-run.json`, exits 0 only if every output passes. A CI step of `Repository integrity`, not a gate of `check.py`; see [Numerical fixtures](#numerical-fixtures). Not Excel evidence |
| `run_scenarios.py` | Runs the function cases and the workbook scenarios of `tests/scenarios/` through the same harness: calls of the eight `SFT_*` functions on the edges of their domains, and a fixture loaded into the template, damaged by one step (a bad value, a missing sheet or name) and run, with Results, Positions and Checks compared with what the design says; writes `test-results/scenario-run.json`, exits 0 only if every case and scenario passes. A CI step of `Repository integrity`, not a gate of `check.py`; see [Function cases and workbook scenarios](#scenarios). Not Excel evidence |
| `run_tests.py` | The one command for every automated suite: `tools/check.py`, `run_fixtures.py` and `run_scenarios.py`, each run whatever the others returned. Exit 0 only if all three passed; 1 if one failed; 2 if none failed but one could not run (LibreOffice missing, or `--skip-libreoffice`), so an incomplete run is never read as a pass. It says that the VBA suites, which need Excel, were not run; see [Running everything](#run-tests) |
| `fixture_keys.py` | Reads the fixture-key and output tables of `docs/methodology/TEST_CASES.md` and turns a fixture into the rows of the prototype's input sheets; shared by `run_fixtures.py` and `tests/derivations/sft_reference.py`, which share nothing else |
| `render_social_preview.mjs` | Renders `docs/assets/SFT_social_preview.html` to `docs/assets/SFT_social_preview.png` at 1280 × 640, and stops if a web font did not load; see below |

<a id="numerical-fixtures"></a>

### Numerical fixtures

```sh
python tools/run_fixtures.py [--report PATH]     # the Python that can import uno, as for lo_regression.py
```

For each case it loads the fixture into the input sheets of
`src/workbook/SFT_Template.xlsx` in a fresh headless LibreOffice document,
checks first that the template's headers and parameters are those the key
tables name, runs `M_Main.RunSFT_Silent` and compares every expected output:
`|actual - expected| <= max(absolute, relative x |expected|)` for a number,
equality for a text. A value that is missing, not a number or not finite
fails, and so does a negative one for a quantity that must not be negative.
The report (`test-results/fixture-run.json`, ignored by Git) holds for each
output the quantity, netting set, transaction, rule, reference class, unit,
expected and actual values, difference, tolerance and status, then the totals
by case and by reference class, the commit and whether the tree was dirty,
the versions of Python and LibreOffice, and `generated`, the only wall-clock
field; everything else is in a fixed order, so two runs of one commit give
the same report. Exit code 0: every output passed; 1: an output failed or a
case could not run; 2: no fixture, or LibreOffice did not start.

The `Repository integrity` workflow runs it as the last step of the required
job, after `check.py --ci`, with the LibreOffice, `python3-uno` and
`python3-openpyxl` of the Ubuntu archive under the system Python
(`/usr/bin/python3`), and keeps the report with the other results. The
`workflow-invariants` gate requires that step and forbids `if` and
`continue-on-error` on it. The unit tests of `fixture_keys.py`,
`run_fixtures.py` and the reference (`test_fixture_keys.py`,
`test_run_fixtures.py`, `test_sft_reference.py`) run in `tool-tests` without
LibreOffice, with a fake engine. The run is LibreOffice in VBA compatibility
mode: it is not Excel evidence, and every expected value is `illustrative`.

<a id="run-tests"></a>

### Running everything

```sh
python tools/run_tests.py [--ci] [--lo-python /usr/bin/python3] [--skip-libreoffice]
```

Runs the gates (`check.py`), the numerical fixtures and the scenarios in that
order and prints one line per suite. Every suite runs, so a failure does not
hide another. The exit status is 0 for PASS, 1 if any suite failed and 2 if
none failed but one did not run, as an exit status of 2 from a suite means
"could not run" (LibreOffice or its Python bridge missing). `--lo-python`
names the Python that can import `uno` and `openpyxl` (on Ubuntu,
`/usr/bin/python3` with `python3-uno`); `--ci` is passed to `check.py` and
needs a clean checkout. The command never counts the Excel suites: the
summary ends by saying that the VBA suites of `tests/modules` were not run
and where their evidence comes from. The `Repository integrity` workflow
keeps running the three commands itself, as separate steps. Its unit tests
are `test_run_tests.py`.

<a id="scenarios"></a>

### Function cases and workbook scenarios

```sh
python tools/run_scenarios.py [--report PATH]    # the Python that can import uno, as for run_fixtures.py
```

`tests/scenarios/functions.json` lists calls of the eight `SFT_*` functions,
written as VBA expressions with VBA arguments, each with one expectation: a
number, within `max(1e-9, 1e-9 x |expected|)`, or a worksheet error. A call
that raises fails whatever it expected. The runner builds one Basic module,
traps each call and reads the outcome back, so that no case stops the rest.
The expected numbers are derived by hand from each function's documented
formula, never from the engine.

`tests/scenarios/workbook.json` lists scenarios: a base fixture is loaded
into the template, steps change it (`set` a cell of an input table, including
its header, to a number, a text, a Boolean, a blank or a formula; `set_name`
a named parameter; `clear` a block; `delete_sheet`; `delete_name`), the
engine runs, and the expectation names what must hold: how the run ended
(`OK`, `STOPPED`, or empty when it raised), each netting set's status, the
Checks lines that must or must not be there, whether Results is empty, how
many transaction rows Positions holds, and whether Checks could be read.
Two more steps serve the reconciliation with a bank's figures (#365,
[RECONCILIATION.md](../docs/methodology/RECONCILIATION.md)): `copy_to_bank`
runs the engine and copies its own figures to BankNettingSets and
BankTransactions, so that a later `set` can move one figure away from them,
and `hide_rows` hides rows of a table, as a filter would. Their expectations
name the result class of a reconciliation row (`recon`, with the sheet, the
ID and optionally the figure and the note), the count of each class
(`recon_counts`, and `recon_only` for the classes that may appear), the line
above each reconciliation table (`recon_info`) and the ReconSummary figures
(`summary`: the counts, the sum and the largest of the differences, the
largest rows). A reconciliation table is read to its first row that is blank
in every column, since a row without an ID is a row. `dashboard` (`true`, or
the run state such as `STOPPED`) checks Home and the Dashboard (#367): after a
completed run every figure must follow from Results, Checks and the
reconciliation rows (the statuses, E\* of the VALID netting sets with the
withheld ones counted apart, E\* by regime and by counterparty class, the ten
largest, the checks by severity, MATCH and DIFFERENCE); after any other run
none may show.
Two steps load a bank file (#366,
[BANK_FILES.md](../docs/methodology/BANK_FILES.md)): `load_bank` loads a file
of `tests/bankfiles/` into a bank sheet through `M_Main.LoadBankFile_Silent`,
the macro of Import file without its dialogs, and `clear_bank` empties a bank
sheet through `ClearBank_Silent`. `loads` lists, in order, the start of the
result line of each such step and the Checks lines that must follow it (the
run rewrites Checks), and `bank` the rows each bank sheet must hold after the
run, with the values given.
The step `rebase_fx` rebases the FX table (#397) through
`M_Main.RebaseFxTable_Silent`, on its `currency` or, without one, on the
reporting currency, as the question after a change of the reporting currency
does; its result line is listed in `loads` too. `exposures` gives the E\* that
Results must show for a netting set, to a relative 1e-9.
The step `download_prices` runs Download prices (#397) through
`M_Main.DownloadClosingPrices_Silent`, from its `source` or from `FX_Source`,
with the test seams of the macro set by a small module: `ecb_answer`, a list
of lines, is the CSV the ECB data portal would answer, and `fault` one of the
failures the seams stand in for (`ecb-offline`, `ecb-http`, `ecb-timeout`,
`ecb-edit`, `ecb-edit-rate`, `ecb-write`, `prices-unavailable`). No request leaves the
harness. Its result line, or `ERROR: ` and the error it raised, is listed in
`loads`. `fx_source` gives the source of the FX rates the result line must
record (`Manual`, `ECB reference rate of 2026-09-30`), and `fx_rates` the
rates the FX table must hold after the run, to a relative 1e-9;
`fx_formulas` gives a rate as it must be entered (`=1.1+0.0355`).
`print_header` is a regular expression the header of a printed page must
match whole after the run (`M_Main.PrintHeaderText`, #402), for example
`Reporting date 2026-09-30 \| REGULATORY \| Run \d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}`.
`operation` (`run` by default, or `validate`) is the button pressed after the
steps: `validate` calls the engine's validation, `M_Engine.Calculate(False)`
as Validate inputs does, without its message box, and the line starts `OK` or
`STOPPED` (#411). `clear` presses Clear outputs, without its message box, and
`none` presses nothing: the line is then that of the last `press` step, a step
that presses a button (`run`, `validate` or `clear`) among the others, so that
an edit after a run can be read without a new run (#373). `insert_rows`
inserts `count` empty rows into a sheet at `row` of a table (0 is its header
row), as a user extends a table (#373).
`results_status` is what the status line of Results must say after the
scenario, by its first words: `CURRENT` (*Results current*), `OUT OF DATE`, or
`NONE` for a blank line (no completed run since the outputs were last
cleared); a line that cannot be read, or reads anything else, fails (#373).
`text_ids` names, for an output sheet (`Results`, `Positions`, `LegCalc`,
`Checks`), the IDs each column must hold as text, as
`{"LegCalc": {"LegID": ["0001"]}}`: an ID such as `00123` read back as the
number 123 fails (#413).
`shaded` lists the input cells that must be shaded after the run, as
`{"rule": "tx-side", "row": 6}` (a rule of `tools/input_rules.py` and a sheet
row), and no other (#372). `shading_exempt` leaves a cell out of the
comparison, as `{"rule": ..., "row": ..., "reason": ...}`, where LibreOffice
cannot evaluate the rule as Excel does (a TRUE typed in a number-formatted
market value reads as 1 there).
A file that is malformed, a repeated id, an unknown step or a base fixture
that does not exist fails the run before any case runs.

After every scenario, lifecycle phase and fixture, the shading rules of the
input sheets are evaluated in LibreOffice on the rows in use (in spare columns,
then cleared) and compared with Checks: every ERROR whose message a rule cites
must have its cell shaded, and after a run that ended OK every shaded cell
must have that ERROR on its row (for a repeated netting-set ID, on its sheet).
The template as built is also run with its demo portfolio: it must end OK and
shade only the asset type BOND of the leg it rejects on purpose
(`template-demo`).

`tests/scenarios/lifecycle.json` lists lifecycles: one document is run several
times with the inputs changed between the runs (a `set`, `set_name`, `clear`,
`delete_*` step as above, `restore_names`, which adds back the workbook names
the earlier `delete_name` steps removed, or `reload`, which writes the base
fixture's inputs again). Each phase names what that run must show (the vocabulary of a
scenario) and may add `same_as`, the number of an earlier phase whose Results,
Positions, LegCalc and Checks it must equal (a rerun, or restored inputs, must
give the same tables), and `matches_fresh`, which compares the phase with a
new document given the same inputs and run once, so that an earlier run
cannot leave a row, a figure or a message behind. The run summary, which
carries a clock, is not compared. The scenarios: a rerun without a change; a
valid run, then a netting set that is INCOMPLETE, then the restored inputs;
the same through a run that stops on a parameter, a run that stops on a text
for the reporting date, a run that ends in a VBA error (the workbook name of
the Checks table deleted, so that Checks cannot be written) and a damaged
header; and rows removed from the inputs.

A third kind of check runs every fixture of `tests/fixtures/` unchanged and
reconciles what the engine wrote with itself, never with the expected values:
for a netting set under a master netting agreement, the currency rows of
Positions sum to Sum E and Sum C, the issue rows give the net and gross
exposure, N and the idiosyncratic term, and E* follows from those terms; for a
netting set without netting, the transaction rows sum to Sum E, Sum C, the FX
term and E*, and each transaction's E* follows from its own terms; for both,
RWA is E* times the risk weight and the own funds requirement is RWA times the
capital ratio; the total row is the sum of the VALID netting sets and counts
them; the headers of the risk weight, RWA and own funds columns say
"(illustrative)" and E* does not; a netting set that is not VALID shows no
figure at all on Results, which would read as 0, and no row on Positions; and
Home and the Dashboard agree with Results, Checks and the reconciliation, as
the `dashboard` expectation checks.

The report (`test-results/scenario-run.json`) lists each case, scenario and
reconciliation with its failures, in a fixed order; exit code 0: all passed; 1: one failed or
a file is malformed; 2: LibreOffice did not start. The `Repository integrity`
workflow runs it after the fixtures with the same system Python, and
`workflow-invariants` requires that step too. Its unit tests
(`test_run_scenarios.py`) run in `tool-tests` with a fake engine.
LibreOffice is not Excel: it does not honour `UserInterfaceOnly`, so the
harness leaves out the `Sheet.Protect` statement of `M_Main` and unprotects
every sheet at load (see the docstring of `lo_regression.py`), which is what
lets the engine clear an output sheet as it does in Excel; it reads
`Not Text Like Pattern` as `(Not Text) Like Pattern` and raises error 13 for a
text, which VBA does not, so the harness writes the parentheses; a Boolean is not
numeric there although `IsNumeric` accepts it in Excel, so the Boolean cases cannot show a regression of that
one fix, which the FormulaTest cases run in Excel do.

### Hero image

The README hero, the website image and the GitHub social preview are one PNG,
rendered from its HTML source. After changing the HTML, for example its
`RELEASE x.y.z` pill at a release, render it again and commit both files:

```sh
npm install --no-save playwright && npx playwright install chromium   # once
node tools/render_social_preview.mjs
```

The page loads its fonts from Google Fonts, so rendering needs the network;
the same HTML renders to the same PNG. A changed PNG is uploaded again as the
social preview in **Settings → General**, by hand.

<a id="documentation-links"></a>

## 🔗 Documentation links

`check_links.py` reads every Markdown file that Git tracks, staged ones
included, and extracts inline links and images, reference definitions
(`[id]: target`), the `href` and `src` of `<a>`, `<img>` and `<source>`
tags, autolinks and bare URLs. Destinations are read as GitHub renders
them, with backslash escapes and character references decoded. Fenced code
blocks, code spans and HTML comments are skipped; a link title is not a
link.

- A relative target is resolved against the file's directory, or against the
  repository root when it starts with `/`. It fails when it leaves the
  repository, is not tracked by Git, is missing from the working tree or is
  an empty file; a tracked directory is a valid target.
- A fragment on a Markdown target, or a same-file `#fragment`, must equal a
  heading slug of that file as GitHub computes it, or an explicit
  `<a id="...">` or `<a name="...">` anchor. The slug is the heading's text
  in lowercase, with letters, marks, digits, `_`, `-` and spaces kept and
  each space turned into `-`; a slug already taken gets the next free
  suffix of its base, `-1`, `-2`, as on GitHub. An
  emoji is removed but its variation selector, a mark, is kept, so
  `## ⚙️ Settings` becomes `#%EF%B8%8F-settings`: link such a heading
  through an explicit anchor. A fragment on any other file, such as `#L10`
  on a script, is not checked.
- Links with a scheme (`https:`, `mailto:`) or starting with `//` are not
  checked here; the [weekly check](#external-links) requests the `http`,
  `https` and `//` ones.

The parser is not a full CommonMark implementation. It supports the
Markdown this repository writes: ATX headings, also after blockquote or
list-item markers on the same line, and single-line setext headings; fences,
also opened after those markers; inline, reference, HTML and bare links. It
does not recognize indented code blocks, setext headings spanning several
lines, list items continued by indentation alone or other container nesting
that the repository does not use. Before writing
such a construct, extend the parser and its tests in the same change.

Each finding is printed as `path:line: message`; exit code 0 means no
findings, 1 findings. `test_check_links.py`, in `tool-tests`, has a fixture
repository for each rule.

## 📚 Wiki

`check_wiki.py` checks a clone of the [Wiki](https://github.com/danielep71/K-SFTs/wiki)
against this repository, offline, before a release or after an edit of the
wiki ([docs/WIKI.md](../docs/WIKI.md)). It is not a gate: the wiki is a Git
repository of its own, outside this repository's checks.

```sh
python tools/check_wiki.py ../K-SFTs.wiki --ref main
```

Every Markdown page of the clone, in any folder, is a page named by its file
name; links are extracted as `check_links.py` extracts them. It fails when:

- a link to a page (a name with no scheme and no `/`, or a
  `https://github.com/danielep71/K-SFTs/wiki/<Page>` URL) names no page, or
  its fragment is not a heading slug or `<a id>` of that page;
- a link to a file of this repository (`…/blob/<ref>/<path>`, `…/tree/<ref>/<path>`
  for a directory) uses another ref than `--ref` (default `main`), names a
  path missing at that ref, or a fragment that is not a heading of that
  Markdown file at that ref, read from Git (`<ref>`, or else `origin/<ref>`);
- a relative path or an `http:` link is used, two pages share a name,
  `_Sidebar.md` or `_Footer.md` is missing, a page other than Home is not in
  the sidebar, or a page lacks the `**Guide, not policy.**` banner.

Links to issues, releases and other sites are not opened. Each finding is
printed as `page:line: message`; exit code 0 means no findings, 1 findings.
`test_check_wiki.py`, in `tool-tests`, has a fixture repository and wiki for
each rule.

<a id="external-links"></a>

## 🌐 External links

`check_external_links.py` checks the external URLs of the same Markdown
files over the network. It is not a gate: the `External link check`
workflow (`.github/workflows/link-check.yml`) runs it every Monday at 04:23
UTC and on manual dispatch, never on pull requests, and it is not a required
check. The job has `contents: read` only and no secret.

```sh
python tools/check_external_links.py --summary test-results/external-links.md
```

It collects every `http` and `https` URL, skips those of this repository,
its raw files and its website, drops fragments and duplicates, and requests
each with GET, following up to 10 redirects within a 25-second budget per
attempt, at most three at a time; a redirect to a URL that is not HTTPS is
not followed and makes the link broken. A timeout, a network failure, 429 or a
5xx answer is retried twice, after 5 and 10 seconds. Each URL is then:

| Class | Answer | Effect |
| --- | --- | --- |
| Verified | 2xx | none |
| Not verifiable | 403, 429, 5xx, a timeout, a network failure or too many redirects | a warning, never a pass |
| Broken | any other answer, such as 404 or 410, or a redirect away from HTTPS | an error: exit code 1 |

The Markdown report, on standard output, in the file given with `--summary`
and in the workflow's job summary, lists each class with its count. Its
classification, retries, redirects and skipped URLs are tested against a
fake fetcher, without network, by `test_check_external_links.py`.

<a id="vba-static-checks"></a>

## 🔤 VBA static checks

The four `vba-*` gates apply the mechanical rules of
[VBA_HOUSE_STYLE.md](../docs/VBA_HOUSE_STYLE.md) and the placement and API
rules of [REPOSITORY_STRUCTURE.md](../docs/REPOSITORY_STRUCTURE.md) to the
`.bas`, `.cls` and `.frm` files that Git tracks, staged ones included; a new
file is checked once it is added. They share the reading and lexing in
`vba_lexer.py`, and each prints how many components it examined: the five
prototype modules in `src/` and the test modules in `tests/modules/`. A PASS
says only that nothing tracked breaks a rule.

**Three different checks.** A static PASS is not a compilation and not a
validation:

| Check | Where | What it proves |
| --- | --- | --- |
| Static checks | `python tools/check.py`, locally and in CI | The source files follow the rules above |
| Compilation | Excel: **Debug → Compile VBAProject** on a [supported host](../INSTALLATION.md#supported-hosts) | The project compiles: names, calls, types, arguments |
| Numerical validation | The regression harness ([#7](https://github.com/danielep71/K-SFTs/issues/7)) against [published or independent cases](../docs/methodology/TEST_CASES.md#completeness-policy) | A rule computes the documented result |

**Modeled hosts.** `vba-conditionals`, `vba-jumps` and `vba-public-api` read
each component once per compilation environment, with the branches of every
`#If` that environment would compile: `vba7-win64`, the supported 64-bit
Excel, plus `vba7-win32` and the pre-VBA7 `vba6-win32`, so that a branch
written for them is still checked. As in VBA, `Win32` is true in all three
and `VBA6`, which means version-6 compatible, is true under VBA7 too.
The symbols are `VBA6`, `VBA7`, `Win32` and `Win64`; `Mac`, any other symbol
and a project `#Const` fail closed, because their value cannot be known.

**Not checked, left to review and to compiling in Excel:**

- module and procedure banners, contracts, units and `UPDATED` dates;
- names of procedures, variables, constants and enumerations, and the
  component prefixes' subject words;
- `ByVal`, `Variant` use, alignment, indentation depth and line length;
- that `src/core/` never touches the Excel object model and holds no
  module-level state, and that the facade holds no formulas;
- the error-handling and cleanup patterns, including the scope of
  `On Error Resume Next`;
- calls: whether a called procedure exists, is visible and gets the right
  arguments. Compiling in Excel checks direct calls.
- **Dynamic calls**: no check resolves a target named in a string or chosen
  at run time, such as `Application.Run`, `CallByName`, `Application.OnTime`,
  `Application.OnKey`, a control's `OnAction` or `Evaluate`, or one passed
  with `AddressOf`. Compiling does not check them either: a misspelled or
  missing target fails only when the call runs, so each needs a test that
  runs it. `Option Private Module` and `Private` do not stop
  `Application.Run` from reaching a procedure; the
  [public API boundary](../docs/REPOSITORY_STRUCTURE.md#-public-api-boundary)
  is a contract, not an access control.

**Design notes.**

- One shared lexer and one finding and exit format; the valid and invalid
  fixtures are in `test_check_vba.py`, run by `tool-tests`;
- ASCII only, not a Windows code page;
- this repository's homes, role prefixes (`CORE_`, `SFT_`, `C`, `ThisWorkbook`
  or `sh`, `M_`, `frm`, `TEST_`, `Example`), component kinds per home and the
  31-character name limit; `Option Private Module` in `tests/modules/` too;
  `Option Base 1`, tabs and trailing white space rejected; no workbook may be
  committed;
- signatures in the inventory without white space just inside parentheses,
  string literals kept as written;
- `Rem` recognized after a `:` separator and after a numeric line label as
  well as at the line start, and `vba-jumps` reading each statement of a
  line separated by `:`, so that `Private Sub F(): ...: End Sub` closes;
- a comment ending in ` _` read as continuing on the next line, as VBA reads
  it, in all four gates, so that a `GoTo`, a label, a directive or a
  declaration on that line is comment text;
- an apostrophe or a colon inside `[...]`, as in `['Sheet 1'!A1]` or
  `[A1:B2]`, read as part of the expression, and every target of
  `On <expression> GoTo` and `GoSub` checked, not only the first;
- `VBA6` true under VBA7, as Microsoft documents it, and no `Declare`
  keyword test on procedure lines, which would also match text inside string
  literals;
- no financial assertion.

Not checked by a gate: calls between procedures, since a static check cannot
resolve dynamic calls; and white space in files other than VBA source, which
`.editorconfig` covers. `check_excel_run.py` is written for this
repository's harness.

<a id="excel-run-evidence"></a>

## 🧾 Excel run evidence

`check_excel_run.py` checks the evidence folder of an Excel run against the
commit the workbook was built from: the exported modules against the
commit's components, the three harness logs against the commit's example
suite, and the host record, which it writes when the folder has none and
it runs on Windows. It is not a gate, since the evidence comes from
a host run; the procedure is in
[INSTALLATION.md](../INSTALLATION.md#recording-an-excel-run).

```sh
python tools/check_excel_run.py <evidence-folder> --commit <commit>
```

Exit code 0 means PASS, 1 a finding. It needs only the standard library and
Git. It has been run on Linux and, for #9's evidence, on Windows 11 in
PowerShell; the other Python tools are run on Linux only. If it fails on
another host, run it from WSL or a Linux checkout with the evidence folder
copied across. Its positive and negative fixtures, built from the commit's
own source, are in `test_check_excel_run.py`, run by
`tool-tests`. The fixture logs are synthetic: they follow the documented
log format, not a recorded run.

<a id="vba-synchronization"></a>

## 🔄 VBA synchronization

`Sync-KSFT-VBA.ps1` imports the repository's VBA into a workbook built from
`src/workbook/SFT_Template.xlsx`, by Excel's VBA object model, in the mode
and with the components that `vba-projects.json` lists. The `.cmd` files
run it for a workbook dragged onto them; `Build-KSFT.cmd` builds the
workbook from the template first (`-FromTemplate`, `-IncludeSheets`) and takes
the mode and the path as arguments. A development synchronization
also prepares an Excel run's evidence folder: it removes an earlier run's
files and exports the workbook's modules. With `-RecordRun`, or
`Record-KSFT-ExcelRun.cmd`, it also runs `SaveExampleEvidence` in the saved
workbook and `check_excel_run.py` against `HEAD`, so one command records the
run. With `-FromTemplate`, or the launcher started without a workbook, it
first builds the workbook from the template. It is optional and needs *Trust
access to the VBA project object model*; the procedure and its safeguards
are in [INSTALLATION.md](../INSTALLATION.md#synchronizing-vba).

It uses this repository's prefixes and homes, skips homes that do not exist
yet, stops without saving when a mode lists nothing, imports forms from the
repository only, and keeps no retired-component list. No test runs it: it
needs Windows Excel. It is
validated by running it on a host: first on 2026-10-24, in development mode
in Windows PowerShell 5.1
([#102](https://github.com/danielep71/K-SFTs/issues/102)).

## 🗂️ Issue triage

`check_issues.py` applies the issue rules of `docs/GOVERNANCE.md` (Triage) to
every open issue and reports findings; it never changes an issue. The
`Issue triage` workflow runs it on issue and milestone events with a
read-only token.
Pull requests are not audited, but their numbers are loaded so that a
dependency section may name one as a reference; it never counts as a
prerequisite. The token therefore needs `pull-requests: read` as well:
without it the issues API omits pull requests.

```sh
GITHUB_TOKEN=<token with issues:read and pull-requests:read> python tools/check_issues.py --repository danielep71/K-SFTs
python tools/check_issues.py --input issues.json --repo-name danielep71/K-SFTs   # issues exported as GitHub REST JSON
python tools/check_issues.py --check-config        # configuration only: forms, catalogue, label guide, Dependabot
```

Each open issue's milestone must be open (`milestone-closed`) and have a due
date (`milestone-due-missing`). Its planned start date must be present
(`start-date-missing`), a real calendar date (`start-date-invalid`) and not
after the target completion date (`start-date-after-target`); its target
completion date present (`target-date-missing`), a real calendar date
(`target-date-invalid`) and not after the date part of the milestone's
`due_on` (`target-date-after-due`; equal is allowed). The dates are the bold
values of the lines `Planned start: **YYYY-MM-DD**` and
`Target completion: **YYYY-MM-DD**` in the body's *Schedule* section (the
first level-2 or level-3 heading whose first word is *Schedule*, such as
`## Schedule — baseline 2026-10-29`); without such a line, the first line
under the issue form's `### 🛫 Planned start date` or
`### 📅 Target end date` heading, where `_No response_` counts as missing.
The section may repeat a line only with the same value (`start-date-conflict`,
`target-date-conflict`); the first one counts. A value is valid only if it
matches `^\d{4}-\d{2}-\d{2}$` and `date.fromisoformat` accepts it, so
`2026-02-30` fails. The milestone's state and due date come from the REST
issue object, so an export read with `--input` must keep the `milestone`
objects whole; a malformed `due_on` stops the audit (exit code 2).

A dependency section that is empty or only `_No response_` is reported
(`dependencies-empty`). After the per-issue findings, each open issue in a
cycle of two or more open issues whose dependency sections name each other,
directly or through others, is reported (`dependency-cycle`); closed issues
and pull requests never close a cycle.

Exit code 0 means no findings, 1 means findings, 2 means the audit could not
run. Offline exports require `--repo-name owner/name`; the required assignee
is read from the bug form and checked for consistency across all forms.
The label catalogue is validated by the synchronization script (Node.js), so a
field the manifest schema does not define is an error. `--check-config` also
checks that the label tables of `docs/GOVERNANCE.md` (Issues) explain every
catalogue label exactly once and no other, and that the labels and assignees
of `.github/dependabot.yml` are in the catalogue and equal to the forms'
assignee; it reads that file line by line, without a YAML library. It also
requires each of the three forms to have required `input` fields with
`id: start_date` and the label *Planned start date*, and, just after it,
`id: target_end_date` and the label *Target end date*, the headings that the
audit reads, reading the forms line by line as well. Its rules
are tested by `test_check_issues.py` in `tool-tests`.

<a id="workflow-invariants"></a>

## 🛡️ Workflow invariants

`check_workflows.py` reads `.github/workflows/*.yml` and
`.github/dependabot.yml` with PyYAML, a real YAML parser, and fails on any of
these findings. A duplicate key fails the load: PyYAML would otherwise keep
its last value and could hide, say, a second `issues:` entry.

- **Actions:** a `uses:` not pinned to a 40-character commit SHA, or an
  `actions/checkout` step without `persist-credentials: false`.
- **Permissions and timeouts:** a workflow without workflow-level
  `permissions`, or with a write permission there; a job without
  `timeout-minutes`; a job with a write permission outside this list:

  | Workflow / job | Write permission |
  | --- | --- |
  | `labels-sync.yml` / `reconcile` | `issues` |
  | `traffic-history.yml` / `collect` | `contents` |
  | `traffic-history.yml` / `alert` | `issues` |
  | `pr-milestones.yml` / `reconcile` | `pull-requests` |
  | `codeql.yml` / `analyze` (not on pull requests) | `security-events` |

- **Required check:** the job of `repository-integrity.yml` must be named as
  the required check of [docs/GOVERNANCE.md](../docs/GOVERNANCE.md#-protection-policy)
  and of the rulesets in
  [docs/REPOSITORY_SETTINGS.md](../docs/REPOSITORY_SETTINGS.md), have no
  `if` and no `strategy`, run on `pull_request` with no filter at all and
  filter `push` only by the protected branches, `main` and `release/**`,
  with no path filter. It
  pins Python and Node.js to exact `X.Y.Z` versions, and its concurrency
  groups a pull request's runs by number, cancelling only an older run of the
  same pull request, while every push or manual run has a group of its own.
- **Default-branch writes:** the condition of `labels-sync.yml`'s
  `reconcile` job must check the default branch.
- **`pr-milestones.yml`:** its events (`pull_request`, never
  `pull_request_target`, which GitHub blocks by default on public
  repositories), its `permissions: {}`, its single `reconcile` job with
  `pull-requests: write` and its condition (a pull request of this
  repository, the schedule, or the default branch) are fixed; the job has one inline `run` step and no `${{` in its
  code. Its concurrency queues each pull request's events separately from
  the scans, and never cancels.
- **`link-check.yml`:** its only events are `schedule` and
  `workflow_dispatch`, so it never runs on a pull request, and its workflow
  and job permissions are `{}` or `contents: read`.
- **CodeQL:** `codeql.yml` has exactly the jobs `analyze-pr`, run only on
  pull requests, with no write permission and one analysis with
  `upload: never`, and `analyze`, run on every other event.
- **Dependabot:** `github-actions` (`/`) and `pip` (`/tools`), the pinned
  ecosystems, are each covered exactly once; no update sets a milestone;
  each update sets `cooldown.default-days: 14`; each update's only priority
  label is `P3`.

`test_check_workflows.py`, in `tool-tests`, breaks each rule on a copy of the
files and expects its finding. It also runs the inline script of
`pr-milestones.yml` against a fake GitHub API: a pull request with a milestone
is cleared, a scan over three pages clears every pull request with a
milestone and no issue, a number that belongs to an issue is refused, a
removal that the read-back does not confirm fails, and the job summary lists
each removal with the milestone title escaped for its table cell.

PyYAML is hash-locked in `tools/requirements-quality-ci.txt`. Without it the
gate is **NOT RUN** locally; when `GITHUB_ACTIONS` is set it runs and fails,
and the tests fail instead of being skipped.

## 📈 Traffic history

`traffic_history.py` merges one collection of GitHub API responses
(`views.json`, `clones.json`, `referrers.json`, `paths.json` and
`repository.json`) into the CSV history of the `traffic-history` branch, and
rewrites the README badge files there. Its `alert` command writes the issue
for a traffic alert when one is due. It needs only the standard library and
no token: the `Traffic history` workflow fetches the responses first and
opens the issue.

```sh
python tools/traffic_history.py merge --raw <responses> --data <history>/data
python tools/traffic_history.py init --data <history>/data   # empty files with headers
python tools/traffic_history.py alert --data <history>/data \
  --milestone-due 2026-12-20 --output alert.json            # written only when due
```

Every response and every existing file is validated before anything is
written, so exit code 2 means the history was left unchanged. The merge,
badge, alert and data rules are in [docs/TRAFFIC.md](../docs/TRAFFIC.md);
`test_traffic_history.py` covers them in `tool-tests`.

## 🔧 Tool versions

| Tool | Version | Source |
| --- | --- | --- |
| Python | 3.13.17 in CI; 3.12 or later locally | `actions/setup-python`, exact version in `repository-integrity.yml` |
| Node.js | 22.23.4 in CI; 22 locally | `actions/setup-node`, exact version in `repository-integrity.yml` |
| Ruff, mypy, PyYAML | 0.17.6, 2.4.1, 6.0.4 | `tools/requirements-quality-ci.txt`, hash-locked for CPython 3.13 on Linux x86_64 |
| actionlint | 1.7.12 | Release archive verified by SHA-256 in the workflow |

Install the same quality tools locally, on CPython 3.13 and Linux x86_64:

```sh
python -m pip install --only-binary=:all: --require-hashes -r tools/requirements-quality-ci.txt
```

On another platform, install the same versions without the lock
(`pip install ruff==0.17.6 mypy==2.4.1 pyyaml==6.0.4`); CI remains the
reference run.
actionlint is available from its
[1.7.12 release](https://github.com/rhysd/actionlint/releases/tag/v1.7.12).

The Python and Node.js versions of the required check are exact, so the
runtime changes only through a reviewed pull request; Dependabot does not
update them. To move to a newer patch of the same series, change both
`python-version` and `node-version` in `repository-integrity.yml` and check
that the runner's setup step reports the new version. A move to another
series is a decision of its own.

## ☁️ Continuous integration

`.github/workflows/repository-integrity.yml` runs `python tools/check.py --ci`
on every pull request, whatever its base, on every push to `main` or
`release/**` and on manual dispatch. It has no path filter, so its `Repository integrity` job
reports on every pull request and can be made a required check.

- A newer run of the same pull request cancels the older one; a push or a
  manual run is never cancelled, so every pushed commit keeps its result.
- The job checks out the exact commit under review without persisting
  credentials and verifies that `HEAD` is that commit. For a pull request this
  is GitHub's test merge of the head into the base.
- The token is read-only (`contents: read`); the job has no write permission,
  secret, approval, merge or alert-dismissal step.
- Every action is pinned to a full commit SHA.
- The Markdown report is added to the job summary, and `test-results/` is
  uploaded as the artifact `repository-integrity-<sha>-<run>-<attempt>`,
  **retained for 30 days**. Download it from the run page.
- The workflow uses no other repository at run time; its only downloads are
  the pinned actions, the locked Python wheels and the actionlint archive.

## 🔍 CodeQL

`.github/workflows/codeql.yml` holds the code scanning configuration, so it
can be read from any commit: the `actions`, `javascript-typescript` and
`python` languages, `build-mode: none`, the `security-extended` query suite,
on pull requests into and pushes to `main` and `release/**`, weekly and on
manual dispatch. A pull request is analysed by the job `analyze-pr`, with no
write permission and `upload: never`; its SARIF is kept as an artifact for 30
days. The other events run the job `analyze`, whose only write permission is
`security-events: write`, to upload the results; `workflow-invariants`
checks this split. The VBA is not analysed. It replaces GitHub's default
setup, which must stay switched off in **Settings → Code security**: both
together would run every scan twice, and GitHub refuses results from this
workflow while the default setup is on. It is not a required check.

## 📦 Dependency updates

`.github/dependabot.yml` proposes weekly version updates each Monday at 05:00
Europe/Rome for pinned GitHub Actions and the Python requirements in `/tools`.
Updates are grouped separately as `github-actions` and `python-tools` against
the active release branch, with the
`ci` and `P3` labels and danielep71 as assignee, with no PR milestone.
During triage, link each PR to an appropriate issue carrying the milestone.
Dependabot reads this file from the default branch, `main`, where it is
active ([docs/GOVERNANCE.md](../docs/GOVERNANCE.md#configured-controls)). A
change to it takes effect once it is integrated into `main`. When a new release
branch is opened, update its `target-branch`. Milestones remain assigned only
to issues.

Nothing merges automatically. Before merging an update:

1. Read the release notes between the old and new versions of each action or
   Python package.
2. For Actions, check that each new pin is a full SHA that the upstream tag
   points to. For Python, review package provenance and compare every wheel
   SHA-256 with PyPI; retain the CPython 3.13 / Linux x86_64 lock contract.
3. Wait for `Repository integrity` to pass on the pull request; actionlint
   checks updated workflows, while Python updates must pass the existing
   hash-required binary installation and quality gates.
4. Review the final diff and head SHA yourself: the code-review bot does not
   review bot-authored pull requests (`docs/GOVERNANCE.md`, Review).

GitHub Actions and Python version updates use a 14-day
`cooldown.default-days` for all packages, and `workflow-invariants` requires
it on every update. Eligible versions are considered at
the next weekly check; this is not a promise of a PR exactly on day 14.
Cooldown applies to version updates, not Dependabot security updates. See the
[GitHub options reference](https://docs.github.com/en/code-security/reference/supply-chain-security/dependabot-options-reference#cooldown).

Dependabot proposals do not replace hash and platform review. If a proposal
cannot preserve the lock contract, regenerate the affected lock entries by
hand and verify the CPython 3.13 / Linux x86_64 wheel hashes against PyPI.
Dependabot's pip updater lists the hash of every published wheel: keep only
the CPython 3.13 / Linux x86_64 one for each package, as in
[#196](https://github.com/danielep71/K-SFTs/pull/196).
The actionlint checksum still requires manual updates: choose a release at
least two weeks old and compare the archive with its release checksums file.
