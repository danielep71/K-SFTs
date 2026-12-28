# 📜 Changelog

All notable changes to K-SFTs are recorded here, from the user's point of
view. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and versions follow
[Semantic Versioning](https://semver.org/spec/v2.0.0.html).
It is not a commit log or a substitute for release evidence. The first
release is **0.2.0**.

## 🧭 Maintenance policy

- Add a material change under `[Unreleased]` in the same pull request as the
  change it describes. A change with nothing for a user to notice (a typo, a
  refactor with no effect) needs no entry.
- Describe the observable result: what exists, what a user or contributor
  can now do, what changed in a contract, and what to do about it.
- Link the issue or pull request that holds the detail.
- Record only evidence that was produced. A static check is not an Excel run:
  say what was and was not run in Excel.
- Until a version is released, edit an existing entry rather than adding one
  that describes a change to an unreleased state: an entry describes what the
  release contains.
- Entries move into a dated section only when a release is prepared
  ([RELEASING.md](RELEASING.md)). A published section is not rewritten; a
  demonstrable error is corrected with a note.

<a id="date-and-version-rules"></a>

### Date and version rules

`python tools/check.py` (gate `changelog`) checks the headings, dates, order,
link references and `VERSION`. What a version number means (`0.y.z`, patch,
minor, major) is checked in review.

| Rule | Standard |
| --- | --- |
| Version | `MAJOR.MINOR.PATCH`, without a leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD`, a real calendar date |
| Ordering | `[Unreleased]` first; releases newest to oldest, by version and date |
| Link references | `[Unreleased]` and every release; a release's points to `…/releases/tag/vX.Y.Z` |
| `0.y.z` | Initial development: no compatibility is promised between versions |
| Patch, minor, major | From `1.0.0`: a compatible correction, a compatible capability, an incompatible change to the public contract |

| Category | Use for |
| --- | --- |
| **Added** | New capabilities, files, checks or tests |
| **Changed** | Changes to existing behavior, contracts, tooling or documentation |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Validation** | Evidence actually produced |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories an entry needs.

<a id="unreleased"></a>

## [Unreleased]

Work of *v0.3.0 - Methodology and numerical assurance*, closed on 2026-12-06
without a release, and of *v1.0.0 - First supported release*, in progress.

### Added

- A layout standard for every sheet of the template (#340),
  [docs/LAYOUT.md](docs/LAYOUT.md), with the inventory of the 18 sheets
  against it. Its measurable part, `tools/sheet-layout.json`, gives the sheet
  order and, by role, the tab colour and the header fill and size; the new
  `sheet-layout` gate (`tools/check_sheet_layout.py`) checks the template
  against it: order, tab colour, columns A and B, frozen panes, zoom,
  gridlines, font, header rows, printing, protection and validation
  messages. Two departures were fixed in `tools/build_template.py`: the
  headers of Params are 9 pt, like those of the other input sheets, instead
  of 11 pt, and every sheet prints landscape and one page wide, Home,
  Dashboard and ReconSummary on one page; no data column, row, formula or
  defined name moved. The print area of every sheet starts in column C,
  without the navigation bar, and ends at the last filled row and column of
  the template (or the bottom of a picture, such as the calculation reference
  of README), so an empty input sheet no longer prints dozens of blank
  pages; every sheet but the three one-page ones repeats its rows down to the
  table header on each page. With macros enabled, `Workbook_BeforePrint`
  calls the new `M_Main.FitPrintAreas` before every print or print preview,
  which ends the print area of every worksheet at its last row with a value
  or the bottom of its last picture, so the rows a user added are printed
  too, also by Print Entire Workbook.
- A footer and a header on every printed page (#402). The footer, the same
  on all 18 sheets and checked by the `sheet-layout` gate, gives the file
  and the sheet, `Page n of N` and the print date and time. With macros
  enabled, the same print writes in the header the state of the last run:
  its reporting date, REGULATORY or WHAT-IF and its time, or why there are
  no results (stopped, inputs validated, outputs cleared, no run yet).
  Printing still does not mark the workbook as changed. On Home, column D
  is wider (155), so that every step of a run fits on one line, and the
  spare column past the bands (I) is narrow (4). The steps of a run keep a
  height of one line each, so that Excel does not size the longest for two.
- The input sheets shade a wrong input where it is typed or pasted, before a
  run (#372). A conditional format, which also sees a pasted value, shades in
  light red each value the engine would reject: a repeated netting-set ID
  (every row), leg ID or code of the haircut, risk-weight or FX table (the
  repetition); a transaction type, side, asset type or issuer type outside
  its list; a currency outside the FX table or an FX code that is not three
  letters; a market value that is not a number above 0; a start, maturity or
  security maturity date that is not a date; a CQS outside 1 to 6; a leg
  whose netting set is not on NettingSets. Each rule repeats the engine's own
  test and cites its Checks message (`tools/input_rules.py`); a value the
  engine accepts, such as a code in lower case or a date pasted as
  yyyy-mm-dd, is not shaded. The demo portfolio shades one cell: the asset
  type BOND of the leg it rejects on purpose. The new `input-rules` gate
  checks that the template holds these rules and no others, and that every
  input column the engine reads has a validation with its messages; after
  every LibreOffice scenario, the shading is compared with the errors on
  Checks, both ways. Nothing changes in what the engine accepts or reports.
  The rules read the FX codes and the netting-set IDs through the workbook
  names `FX_Codes` and `NettingSet_IDs` and hold no array constant: Excel does
  not open a workbook whose conditional format refers to another sheet or
  holds one, which the gate now reports on every sheet.
- A navigation bar in column A of every sheet, and a triangle that hides and
  shows it (#341). The bar lists the 18 sheets in six sections (Start,
  Inputs, Outputs, Reconciliation, Tests, Reference), each sheet a button with
  a link to it, the current sheet highlighted and not linked, and the tab
  colour of each sheet on its button. Start and Inputs sit in the frozen rows,
  so they never scroll; the other sections sit below them and scroll with the
  rows. Columns A (18 wide, in the colour of the brand band) and B (a 2-wide
  gutter) are frozen on every sheet, so the bar stays in view when a sheet
  scrolls sideways; no table, header or input column moved. The small
  triangle in B1 of every sheet runs `ToggleNavigationBar`: it hides column A
  and all the shapes of the bar on every sheet at once, and shows them
  again; the links need no macro, so the bar works with macros disabled. The
  bar is drawn into the template by `tools/navigation_bar.py`, which
  `tools/build_template.py` calls, and `tools/test_navigation_bar.py` checks
  that every sheet holds both blocks and both triangles, links every other
  sheet in order and that `M_Main` names them as the tool draws them. To make
  room for the wider margin the right end of the title row moved from
  1,256 px to 1,368 px from the left edge of the sheet; the last frozen row of Home and the
  placeholders is a little taller, to hold the top block. Checked with the
  static gates and the LibreOffice regression, and in Excel: the hide and the
  show of the bar, with its shapes, passed on every sheet (the
  `navigation-bar` case of `TEST_Buttons`, 2026-12-06).
- A **K-SFTs** tab on the Ribbon of the macro-enabled workbook (#342), with
  four groups: Run (Run SFT, with Validate inputs in its menu, and Clear
  outputs), Bank figures (a menu that imports a bank file into either bank
  sheet or clears it, #366), Navigate (Dashboard, a Go to menu of the 18 sheets in the
  sections of the navigation bar, and a button that shows or hides the bar
  of every sheet) and Help (the help of the sheet you are on, README and
  Checks). Every command runs the macro its sheet button runs, so the
  protection, the busy guard and the messages are the same; the sheet
  buttons stay. The tab is defined by `src/workbook/customUI14.xml`, answered
  by `M_Ribbon` (`RibbonAction` and `RibbonGoTo`, a host-only surface, not
  listed in `docs/PUBLIC_API.txt`) and embedded with its twenty-two icons in the
  template by `tools/build_template.py`, so a workbook saved from the
  template as .xlsm has it. `tools/test_ribbon_contract.py` checks that the
  XML, the contract of [docs/RIBBON.md](docs/RIBBON.md), the callbacks and
  the sheets agree, and `TEST_Buttons` has a case for the maps (`ribbon`).
  The tab was checked by hand in Excel at `f69809c`: selected at opening,
  and with macros disabled it shows but does nothing, the sheets staying
  reachable through the navigation bar
  ([tested environments](INSTALLATION.md#tested-environments)); the
  `ribbon` case has not been run in Excel yet.
- The reconciliation with a bank's figures (#365,
  [RECONCILIATION.md](docs/methodology/RECONCILIATION.md)): five of the
  placeholder sheets are built. **BankNettingSets** and **BankTransactions**
  take a bank's figures per netting set (Sum E, Sum C, net, gross, N, the
  two netting terms, the FX term and E\*) and per transaction (E, C, the
  haircut-adjusted E and C, E\*), with an amount scale and an absolute and a
  relative tolerance above each table (default 1, 1 and 1%). After a
  completed **Run SFT**, `M_Reconcile` compares them with Results, LegCalc
  and Positions through `CORE_Reconcile`, which touches no sheet, and writes
  **Reconciliation** and **TransactionReconciliation**: one row per figure,
  classed MATCH, DIFFERENCE, NOT APPLICABLE, MISSING IN CALCULATOR, NOT IN
  BANK FILE, DUPLICATE, WITHHELD, EXCLUDED or INVALID INPUT, with the
  difference, the relative difference and the reason, and a line above the
  table with every count; the message after the run adds one line per
  sheet. **ReconSummary** is formulas only: the count of each class, the
  sum and largest of the differences and the five largest differences, for
  the rows the filter of each sheet shows. Validate inputs, Clear outputs
  and a run that stops empty the reconciliation sheets and say why. A net
  margin balance is entered as a cash leg of an existing transaction. The
  settings sit on the bank sheets, not on Params as the issue proposed, so
  no Params name moved. 26 `recon-` workbook scenarios cover the classes,
  the tolerances, the scale, the margin legs and the summary in LibreOffice
  (`run_scenarios.py` gained the `copy_to_bank` and `hide_rows` steps); the
  formats of the bank sheets and the reconciliation after a run were checked
  by hand in Excel at `f69809c`
  ([tested environments](INSTALLATION.md#tested-environments)). A bank's
  figure is a reference, not a validation.
- **Home** and the **Dashboard** (#367), the last two placeholder sheets,
  formulas only. Home says what the workbook calculates and refuses, gives
  the steps of a run with a link to each sheet, the version of the template
  and the state of the last run (NOT RUN, COMPLETED, STOPPED, VALIDATED or
  CLEARED, read from the summary line of Results), with the netting sets by
  status and the errors and warnings on Checks. The Dashboard, on one
  landscape page: netting sets by status; E\* of the VALID netting sets with
  the withheld ones counted beside it, never in it, and the illustrative RWA
  and own funds requirement; E\* by regime and by counterparty class; the ten
  largest VALID netting sets; the checks by severity; MATCH and DIFFERENCE of
  each reconciliation sheet. Without a completed run no figure shows and the
  line under the state says why. No macro writes either sheet; new names
  `Home_State`, `Dashboard_State`, `Dashboard_EStar` and
  `Dashboard_Withheld`. `run_scenarios.py` reads both sheets after every
  fixture run and checks each figure against Results, Checks and the
  reconciliation, and four scenarios cover an INCOMPLETE, two stopped and a
  reconciled run. Checked by hand in Excel at `f69809c`: Home and the
  Dashboard after a valid, an INCOMPLETE and a stopped run, each printed on
  one page ([tested environments](INSTALLATION.md#tested-environments)).
- A bank's figures can be loaded from a file (#366,
  [BANK_FILES.md](docs/methodology/BANK_FILES.md)). **Import file** on
  BankNettingSets and BankTransactions, and the Bank figures menu of the
  Ribbon, read a CSV or text file (semicolon, comma or tab, UTF-8 with or
  without byte order mark or Windows-1252, a decimal point or comma) or the
  first sheet of a workbook, opened read-only with its macros disabled. The
  headers are those of the sheet or documented aliases, in any order; a file
  with an unknown, repeated or missing ID header, or a value without a
  header, is refused whole and the sheet is left as it was; a row without an
  ID, with a figure that is not a number or with a text starting with `=` is
  rejected with a WARNING on Checks naming the file, line and column. A load
  asks before replacing the figures on the sheet, writes the time, file name
  and counts in the cell above the table, and empties the reconciliation it
  makes stale; only the file's name is kept, never its folder. **Clear bank
  figures** empties a bank sheet after a confirmation, keeping its scale and
  tolerances. The reading is `CORE_BankFile`, which touches no sheet; new
  names `BankNS_LoadInfo` and `BankTX_LoadInfo`; macros
  `LoadBankNettingSets`, `LoadBankTransactions`, `ClearBankNettingSets`,
  `ClearBankTransactions`, and `LoadBankFile_Silent` and `ClearBank_Silent`
  for automation. 16 `bank-file-` workbook scenarios load the synthetic files
  of `tests/bankfiles/` (stored byte for byte) in LibreOffice through the new
  `load_bank` and `clear_bank` steps; workbook files, the file dialog and the
  confirmations are Excel only. Bank files were loaded by hand in Excel at
  `f69809c`: CSV, tab-separated text and `.xlsx` with `#N/A`, and an `.xlsx`
  left open was refused
  ([tested environments](INSTALLATION.md#tested-environments)).
- Download prices and the FX source of every run (#397).
  A Download prices button beside the FX table of Params writes the rates of
  the reporting date, from the source chosen on its left: **ECB reference
  rate** (the last fixing on or before the date, within 7 days, crossed
  through the euro for another reporting currency; one HTTPS request to the
  ECB data portal with the currency codes and two dates) or **Closing price**
  (Excel's STOCKHISTORY, Microsoft 365, polled for up to 30 seconds). It asks
  first, writes values only, leaves a currency without a price as it was and
  lists it, and puts every rate back on an error, a formula as that formula;
  an edit, a save or a close while it waits stops it. The date and the source show on the right of the
  table. Every run records its FX source in the run summary: `<source> of
  YYYY-MM-DD`, `Manual`, or `Manual (edited after … download)` once a rate is
  changed by hand; a rebase keeps a downloaded table as downloaded.
  An edit of the reporting date or of any cell of the FX table while it
  waits refuses the prices, so a rate typed meanwhile is never written over.
  `M_Main.DownloadClosingPrices_Silent` does it for automation. Fourteen
  workbook scenarios check the ECB rates (with test answers, not the
  network), the cross through the euro, the last fixing, the refusals that
  change nothing, a rate typed while waiting, the rates (and a rate formula)
  put back and the source recorded; STOCKHISTORY, the polling timer, the
  real request, the button and the save and close events are not run by the
  LibreOffice harness and need the Excel run.

- Check the wiki before a release (#368). `tools/check_wiki.py` checks a
  clone of the wiki offline: every link to a page and its heading, every
  link to a file, directory or heading of this repository at the expected
  ref, the sidebar, the footer, and the "Guide, not policy." banner that names
  the repository documents each page follows. [docs/WIKI.md](docs/WIKI.md)
  describes the wiki, its rules and how to publish a change, and
  [RELEASING.md](RELEASING.md#wiki) has a step that brings the wiki to each
  published version.
- Results says whether it is out of date (#373). A status line below the run
  summary reads *Results current* after a completed run and *OUT OF DATE*,
  shaded, after an edit of a netting set, a transaction (its comment aside) or
  anything on Params, until the next run. A completed run copies the inputs,
  each sheet down to the last row it uses, into hidden columns of Results
  (`M_Sheets.StoreRunInputs`; a text as `T:` and the text, an error value as
  `E:`) and writes how many rows it copied; one array formula per input column
  counts the cells that differ from the copy, a number by value and a text
  exactly, and the cells filled below it, so the line holds with macros
  disabled and rows inserted into a table are compared too. Validate inputs, a
  stopped run and Clear outputs empty the copy (`ClearRunInputs`) and leave
  the line blank. The note on withheld netting sets moves up two rows.
  Twenty-two scenarios edit an input after a run and read the line, and two
  more read it current with IDs made of digits and with an error value; the
  scenario runner gains the `press` and `insert_rows` steps, the operations
  `clear` and `none` and the expectation `results_status`. No figure and no
  message changes.
- Every line of Checks names its rule, its field and its origin (#373). Checks
  has three more columns, *Code*, *Field* and *Origin*, and a filter on its
  header: the code is stable and case-sensitive (`LEG-MV`, `NS-FLAG`,
  `PRM-DAYSYEAR`...), the field is the input column or parameter concerned
  (one code serves every Y/N column of NettingSets, told apart by the field),
  and the origin is the procedure that raised the line. A run, Validate inputs
  and a bank load clear the filter criteria before writing, so no line is
  hidden; the protection of Checks allows filtering, in the template and when
  the macros protect it again, and the `sheet-layout` gate fails on a sheet
  whose filter its protection does not allow. The 105 codes, with their severity, meaning and what to do, are
  listed in [docs/CHECK_CODES.md](docs/CHECK_CODES.md); the new
  `check-codes` gate (`tools/check_codes.py`) fails on a line written without
  a literal code, a code not listed or listed with another severity, and a
  listed code never raised. The workbook scenarios fail on a Checks line with
  a code not listed, of another severity or without an origin, and every
  check they list names its code, and its field where one applies; two more
  scenarios read a shared code told apart by its field and the code of a run
  with no message. The texts of the messages and every figure are unchanged;
  a consumer should match the Code, not the wording of the Message.
- The workbook opens on a Cover (#423), a new first sheet before Home: the
  version, the title and the regulatory basis; the key facts by formula, so
  that they hold with macros disabled (reporting date, reporting currency,
  regime, the state and time of the last run, E\* and the VALID netting sets
  of a completed run); links to Home, the Dashboard and README; *Entity* and
  *Classification* cells for the printout, the only cells to type in; and a
  mosaic in shades of the navy of the template. A yellow notice in row 2 says
  that macros are disabled: with macros enabled the workbook hides it when it
  opens (`Auto_Open`, `M_Main.OpenOnCover`) and shows it again for every save,
  so that a copy opened without macros has it. The Cover has no navigation
  bar and is listed first in the bar of every other sheet and in the Ribbon's
  *Go to*; it prints on one landscape page without header or footer. It is
  written by `tools/cover_sheet.py` and checked within the `sheet-layout`
  gate; the button suite gains a case on the notice (9 cases, 21
  assertions). The template has 19 sheets; no figure and no message changes.
- The Cover takes the look of the owner's cover design (#428): its mosaic,
  taken cell by cell (12,045 cells in 357 shades, rows 1 to 86, columns AZ to
  GJ) and kept in `tools/cover-mosaic.txt` in place of a mosaic drawn from a
  seed; its grid (columns of 11 px, rows of 13 px, one landscape page
  A1:GK87); and its colours and sizes for the title, the subtitle and the
  links. The key facts, the links and the two fields take two rows each, so
  that the mosaic keeps its proportions, and the values of the key facts
  reach column AX: *Last run* with its date and time was cut off. The
  `sheet-layout` gate fails on a fill of the Cover other than the mosaic's.

### Changed

- `DaysPerYear` on Params is chosen from a list of the day counts 366, 365,
  364 and 360, and `CORE_Engine.LoadParams` refuses any other value, a pasted
  365.25 or 0 included, with *"Parameter … is not one of 366, 365, 364 or
  360."* instead of *"outside [360, 366]"*; the run stops as before (#420).
  The default 365 and every figure are unchanged. The counts of README and
  ASSURANCE follow: 23 gates, 127 workbook scenarios. Not yet run in Excel.

- The calculation of the eight `SFT_*` functions moves into the core, in the
  new module `src/core/CORE_Formulas.bas`, first step of #249. `SFT_Formulas`
  keeps the worksheet functions, with the same names, arguments and results
  (`docs/PUBLIC_API.txt`): it reads a range argument as its values and calls
  `CORE_Formulas`, which `CORE_Engine` now calls instead of the facade. The
  core module uses no Excel constant (its error codes are the values of
  `#NUM!`, `#VALUE!` and `#REF!`) and no range. No result changes: the
  LibreOffice regression (118 figures), the function cases and the workbook
  scenarios are unchanged. Not yet run in Excel.
- The engine's reading and writing of the sheets moves out of the core,
  second step of #249. The new module `src/workbook/M_Engine.bas` runs the
  engine on the workbook (`Calculate`, which the Run SFT and Validate inputs
  buttons call): it checks the layout, reads the parameters, the Params
  tables and the input sheets in one block each, and writes the rows that
  `CORE_Engine` builds. The sheet helpers move from `CORE_Util` to the new
  module `src/workbook/M_Sheets.bas`. `CORE_Engine` and `CORE_Util` no longer
  touch a worksheet. No message or result changes: the LibreOffice
  regression (118 figures) and the workbook scenarios are unchanged. Not
  yet run in Excel.
- A new gate of `python tools/check.py`, `vba-core`
  (`tools/check_vba_core.py`), refuses in `src/core/` any Excel object,
  Range member or Excel constant and any call into `src/workbook/` or
  `src/modules/`, third step of #249. `docs/REPOSITORY_STRUCTURE.md` and the
  house style admit the one run state of `CORE_Engine` and the direct calls
  of `M_Engine` and `M_Main` to it; the methodology names `CORE_Formulas`
  where the formulas are implemented.

- Quote the FX rates of Params as the market does (#397, behavior change).
  The rate column of the FX table is now **units of the currency per 1 unit
  of the reporting currency**, so with a EUR reporting currency EUR/USD 1.16
  is entered as 1.16; it was units of the reporting currency per unit, which
  asked for 0.86. The engine divides a market value by the rate where it
  multiplied. The headers are now `Currency Code`, `Currency Description` and
  `Units of ccy per 1 unit of reporting ccy`, with a `Pair` label beside them
  (`EUR/USD`). A workbook that still has the old rate header is refused, with
  a note telling the user to invert every rate and rename the headers: the
  rates are never converted silently. A reporting currency whose rate is not 1
  (within 1E-7) stops the run with the convention and what to do. The table of
  the template lists the euro and the 29 currencies of the ECB reference rates
  at the ECB fixings of 2026-09-30, the demo reporting date. The reporting
  currency is chosen from that list; ten spare rows below the table are
  unlocked input cells with the same rules, so that a currency is added below
  the last row with the sheet protected. The demo portfolio, the fixtures in
  another currency (USD 1.1355, GBP 0.85463), the Python reference and the
  expected values follow. Two workbook scenarios check the refusal and the
  rate of the reporting currency; `tools/test_fx_table.py` checks the
  headers, the rates, the Pair label and the spare rows. Checked with the static gates, the fixtures,
  the scenarios and the LibreOffice regression; not yet run in Excel.
- Offer to rebase the FX table when the reporting currency changes (#397).
  The rates are units of each currency per 1 unit of the reporting currency,
  so after a change of the reporting currency on Params they are still those
  of the old one, and a run stops because the new reporting currency is not 1.
  The workbook now asks, with No as the default, whether to rebase the table:
  every rate is divided by the rate of the new reporting currency, which
  becomes 1, so no conversion changes. A rate that is a formula or not a
  number above zero stays and is listed; a formula as the rate of the new
  reporting currency refuses the rebase, and so does a currency cell that
  holds a worksheet error, since the rows are read past it as a run reads
  them. Nothing is asked in silent mode or
  while an operation runs, and an error puts every rate back.
  `M_Main.RebaseFxTable_Silent` does it for automation and returns
  `RESULT=REBASED; currency=…; divisor=…; rates=…[; not_rebased=…]`,
  `RESULT=UNCHANGED` or `RESULT=REFUSED; reason=…`. The run's error on the
  rate of the reporting currency now names the rebase. Five workbook
  scenarios check the rebase (E\* in USD is the EUR one times the rate), a
  refusal, a table already on the currency, a rate left as it was and the run
  stopped without a rebase; LibreOffice reads a worksheet error as 0, so
  `tools/test_fx_table.py` checks the refusal on a currency error in the
  source; `ThisWorkbook.Workbook_SheetChange` and the
  question are not run by the LibreOffice harness and need the Excel run.

- The commands are shapes, not form controls. Run SFT, Validate inputs and
  Clear outputs are rounded rectangles with their macro assigned, in the title
  row of NettingSets, Transactions and Results, right of the title and of the
  frozen columns; the dark ones run the calculation, the light one clears.
  The **Sheet help** of the Ribbon runs the new `ShowSheetHelp`, which shows what the sheet is for, how to fill or
  read it and its rules, in a message box (under 1,000 characters; the
  placeholders say which issue builds them). No sheet has a Help button: the
  one each sheet first had repeated the Ribbon and was removed. The placeholders freeze their
  title rows, like every sheet, so that the buttons never scroll away.
  `tools/test_template_buttons.py` checks the tab order, the title texts, the
  shapes, their macros, the absence of Help and the gaps; `tools/test_sheet_help.py`
  checks a text for every sheet. Checked with the static gates, the fixtures,
  the scenarios and the LibreOffice regression; the click of each button is
  not yet run in Excel (#340).
- A click on a button now looks like a press (#340): the shape moves 2 pixels
  down and to the right and changes colour (lighter for the dark Run SFT and
  Validate inputs, darker for the light Clear outputs) for about a
  tenth of a second, then goes back, before the operation starts, so a long
  run never leaves a button pressed. `PressFeedback` is the first statement of
  `RunSFT`, `ValidateInputs`, `ClearOutputs` and `ShowSheetHelp`; it finds the
  shape through `Application.Caller`, does nothing in silent mode or when the
  macro was not started by a shape (Alt+F8, a test) and never stops the
  operation if it fails. The released shape is redrawn before the operation
  starts. The sheet help opens its message box after the macro has returned
  (`ShowSheetHelpNow`, run by `Application.OnTime`; at once in silent mode),
  because a message box opened inside the macro stayed over a button still
  drawn pressed. All four buttons were seen reacting in Excel, and Help was
  seen showing its message box with the button released (#340).
- A button suite for Excel exists (#340): `TEST_Buttons.RunButtonTests` checks
  that no sheet has a Help button, that NettingSets, Transactions and Results each hold their group
  of three commands with their macros, and clicks them (the macro assigned to
  the shape is run by name, in this workbook, with its sheet active, in silent
  mode): Run SFT fills Results, Validate inputs empties Results and lists the
  findings on Checks and Clear outputs empties Results. It also presses the
  three commands of Results and
  checks that each moves 2 pixels down and to the right, changes colour and
  goes back when released. A last case checks that every sheet has the shapes
  of the navigation bar, that its two triangles run `ToggleNavigationBar`, and
  that the click of the one hides column A and every shape of the bar on every
  sheet and the click of the other shows them again (#341). The calculation
  mode, events, screen updating and the active sheet are put back, and the
  bar is shown again; the suite never saves the workbook. A
  passing run ends with
  `RESULT=PASS; suite=buttons; cases=8; assertions=17`.
  `tools/test_vba_buttons.py` checks its counts, its order, its cleanup and
  that the sheets, shapes and macros it names are those the template builder
  writes. The mouse is not simulated. The suite ran in Excel on 2026-12-06:
  PASS (8 cases, 18 assertions, 0 failures), before the Help buttons were
  removed. A shape bound to
  another workbook fails the suite instead of being clicked as this
  workbook's macro (#340).
- The template has 18 sheets in a new tab order: Home, Params, NettingSets,
  Transactions, Dashboard, Results, Positions, LegCalc, Checks,
  BankNettingSets, Reconciliation, BankTransactions,
  TransactionReconciliation, ReconSummary, TestCatalogue, FormulaTest,
  Basel_vs_CRR and README. The seven new sheets are placeholders that hold
  only their title and a note; #365 to #367 build them. On every sheet the
  texts of the title bands moved from B1 and B2 to C1 and C2, without
  indent. Sheets are still looked up by name, so a macro or formula is not
  affected. Checked with the static gates, the fixtures, the scenarios and
  the LibreOffice regression; not yet run in Excel (#340).
- Traffic collection uses a repository-scoped GitHub App installation token
  instead of a personal token. Configure `TRAFFIC_APP_CLIENT_ID` and
  `TRAFFIC_APP_PRIVATE_KEY` in `analytics` before integration; retire the old
  personal token only after a successful collection. Tests enforce that the
  key and installation token stay in their respective steps (#272).
- The active release branch is `release/1.0.0`, created from `main` on
  2026-12-06 for the milestone v1.0.0; task branches start from it, and
  Dependabot targets it. It follows `release/0.3.0`, which was created from the
  `v0.2.0` commit and kept after its milestone closed without a release (#228).
  The closed `release/0.1.0` and `release/0.2.0` are deleted; `main` keeps
  their content (#232).
- The README header follows my other engine's: a *Release 0.2.0* badge
  replaces *Status: Prototype*, a *Regression* badge replaces *Static
  gates*, a second row shows the last commit, downloads, open P1 to P3
  issues and stars, and the hero image's pill reads *Release 0.2.0*.
  The hero image is now a PNG, `docs/assets/SFT_social_preview.png`
  (#235).
- The traffic history keeps what my other engine's keeps: each snapshot
  also records stars, forks, watchers and open issues; the workflow writes
  clones, visitors (14 days) and visits badge files, shown in the README;
  and a traffic alert issue is opened when views or clones spike, stars or
  forks increase, or a new referrer brings 5 or more views (#236).
- The hero image is rendered from an HTML source,
  `docs/assets/SFT_social_preview.html`, by
  `tools/render_social_preview.mjs`, as for my other engine. It shows
  demo figures of the prototype and its independent reference instead of
  the generated illustration (#239).
- The supported scope of v1.0.0 is decided, in
  `docs/methodology/SUPPORT_MATRIX.md` (#172): CRR is the only regime;
  all five products and the prototype's collateral rules are supported
  (D4, D6); E* and its intermediate amounts are the supported output, and
  the risk weight, RWA and own funds requirement are illustrative (D7);
  CCP exposures, the BCBS regime and reporting dates before 2025-01-01
  are out of the supported scope, and #248 makes the workbook reject them.
  The core/worksheet separation is waived until v1.0.0 (#249).
- Labels and settings documentation (#254): `docs/GOVERNANCE.md` explains
  every label in *Label | Use* tables, and `check_issues.py --check-config`
  fails when a catalogue label is not explained exactly once, or when
  `.github/dependabot.yml` sets a label outside the catalogue or another
  assignee. When the verification after a label reconciliation fails,
  `labels-sync.mjs` now publishes one summary, `failed`, instead of a
  `reconcile` summary followed by a `failed` one.
  `docs/REPOSITORY_SETTINGS.md` names the ruleset *Protect main* and lists
  private vulnerability reporting.
- Governance checks (#261): the workflow *Keep milestones issue-only*,
  `.github/workflows/pr-milestones.yml`, removes a milestone set on a pull
  request, on each pull request event and in a daily scan; a push or a
  manual run executes only the default branch's copy. A new gate,
  `workflow-invariants` (`tools/check_workflows.py`), reads the workflows and
  `.github/dependabot.yml` with PyYAML and fails on an action not pinned to a
  full SHA, a checkout that persists credentials, a missing permissions block
  or timeout, a write permission outside the allowed list, a filter or
  condition on the required `Repository integrity` job, a reconciliation that
  no longer checks the default branch, a change to the milestone workflow's
  shape, or a Dependabot update that is duplicated, sets a milestone or is
  not `P3`. PyYAML 6.0.3 joins the hash-locked tool requirements.
- CI hardening (#279): the required check pins Python 3.13.17 and Node.js
  22.23.4, and a newer run of the same pull request cancels only that pull
  request's older run, while each push keeps its own run.
  `tools/check.py --ci` reads the working tree again after the gates and
  fails if a gate left a change behind; mypy also reports unreachable code
  (`warn_unreachable`), which `mypy-strict-probe` proves active.
  *Keep milestones issue-only* queues each pull request's events separately
  from its scans. `workflow-invariants` checks the exact versions and both
  concurrency settings.
- A clones spike no longer raises a traffic alert (#282): clones include
  every CI checkout. Views spikes, more stars or forks and new referrers
  still do; clones stay in the history, the badge and the alert's table.
- `CODE_OF_CONDUCT.md` states the expected behaviour, what is not accepted
  and how to report a problem privately (#282).
- Issue triage (#278) also runs on milestone events and reports an open
  issue in a closed milestone, or without a real target completion date on
  or before its milestone's due date (the *Schedule* line, else the new
  required *Target end date* form field). The Bug report gains an optional
  *Evidence, workaround or recovery* field and the Enhancement form an
  optional *Alternatives considered* field.
- Documentation links are checked (#280): a new offline gate, `links`
  (`tools/check_links.py`), fails on a relative link to a missing, empty,
  untracked or out-of-repository file, or to a heading or anchor that does
  not exist; the weekly *External link check* workflow reports every
  external URL as verified, not verifiable or broken, and is not a required
  check.
- CodeQL is configured in `.github/workflows/codeql.yml` (#281): Actions,
  JavaScript/TypeScript and Python, `security-extended` queries, on pull
  requests and pushes to `main` and `release/**` and weekly. It replaces
  GitHub's default setup, which is switched off in the settings.
- The workbook follows the support matrix (#248): a `BCBS` regime on
  Params or in a table row, and a reporting date before 2025-01-01, stop
  the run; a `BCBS` netting set and the `QCCP` counterparty class make the
  netting set INVALID. The risk weight, RWA and own funds requirement are
  labelled illustrative on Results, in the run's closing message and in the
  template text. The QCCP row leaves the risk-weight table, so the
  reference parameter set is now `CRE22-CRR-2026-10-30`; Results writes no
  `TOTAL BCBS` row. The demo's BCBS-MNA and CRR-QCCP netting sets stay as
  refusal examples; E\* of every supported netting set is unchanged. The
  NettingSets class header no longer lists QCCP, so a workbook built from
  the 0.2.0 template fails the layout check: build it again from the new
  template.

- The CCR framework diagram (`docs/assets/CCR_framework.svg` and `.png`)
  uses the project names K-SACCR and K-SFTs, and its CCP capital box names no
  project, as in the K-Risk Engines copy it now matches byte for byte;
  `NOTICE.md` describes the names (#289).
- A sync pull request needs no new Codex review only when its head is the
  integration's merge commit, its diff against the release branch is empty,
  and the integration's final-head review covered the same tree; its record
  names that review (#300). `Repository integrity` still runs on it.
- Every VBA module follows one house layout (#307, #311), described in
  `docs/VBA_HOUSE_STYLE.md`: a nine-field header on every module and
  procedure, section banners, intent comments, aligned block layout,
  `VBA.`-qualified library calls (optional in new code), `vbNullString`, explicit compare modes, `Case Else` in every
  `Select Case` and spelled-out names instead of single-letter locals. New
  procedures take their module's role prefix; new constants, enums and
  types take `SFT_`. The calculation is unchanged: the LibreOffice
  regression gives the same 118 figures, and `tools/lo_regression.py`
  removes the `VBA.` qualifier, which LibreOffice Basic does not know, from
  its in-memory copy.
- `.gitignore` also excludes keystores (`*.jks`, `*.keystore`, `*.kdbx`)
  and private SSH keys by their default names (`id_rsa*`, `id_ed25519*`);
  public halves (`*.pub`) stay trackable (#320).
- GitHub Actions version updates wait the same 14-day cooldown as the
  Python tools, and `workflow-invariants` requires
  `cooldown.default-days: 14` on every Dependabot update (#318).
- `Repository integrity` runs on every pull request, whatever its base, so
  a stacked pull request based on a task branch is checked before it is
  retargeted; pushes still run only on `main` and `release/**`.
  `workflow-invariants` requires the unfiltered `pull_request` trigger
  (#321).
- *Keep milestones issue-only* reads each pull request back after removing
  its milestone and fails if the milestone is still set, and its job
  summary lists each pull request and the removed milestone's title (#316).
- CodeQL analyses a pull request read-only: the job `analyze-pr` has no
  write permission, uploads nothing to code scanning and keeps the SARIF as
  an artifact for 30 days; pushes, the weekly run and manual runs upload as
  before. `workflow-invariants` checks the split (#317).
- Documentation links use HTTPS (#319): the `links` gate reports a plain
  `http:` link, and the weekly external check treats a redirect away from
  HTTPS as a broken link instead of following it.
- Issue triage (#322): the bug, documentation and enhancement forms ask a
  required *Planned start date*, and the audit reports a missing, invalid or
  late start date (after the target), an empty or `_No response_`
  dependency section, open issues in a dependency cycle, two different
  `Planned start` or `Target completion` lines, and a milestone without a
  due date. A target on the milestone's due date still passes.
- Label reconciliation (#315): a `--dry-run` reconcile now prints the whole
  plan, marks each deletion that a reconcile would refuse with its users or
  the reason its use cannot be determined, and succeeds. A label whose name
  contains a comma is checked by reading every issue and pull request
  instead of being refused outright, and is still refused when that read is
  malformed or reaches its page limit. A refusal names up to ten users per
  label, with "and others" beyond.
- The supported rules are traced to the CRR (#173):
  `docs/methodology/RULES.md` quotes each provision from the registered
  copy with its page and states its formula in the code's notation, and
  `docs/methodology/PARAMETER_CHECK.md` compares every parameter of the
  template with it (119 rows: 50 match, 4 differ, 40 are not in the
  registered source, 25 are user inputs). Article 285, on which the 20-day
  holding period and its doubling after margin-call disputes rest through
  Article 224(2), is registered as a second extract of the same CRR text
  and transcribed as `CRR.285.3` and `CRR.285.4`: the 20 business days and
  the doubling match it, and the quarter and dispute conditions are entered
  by the user, not computed. The traceability table of
  `docs/methodology/README.md` holds 20 rules, none validated. The other
  differences found were decided on 2026-12-01 without changing a
  calculation: the 0% adjustment stricter than Article 227, the 30% for
  non-eligible securities lent under margin lending, the value weighting of
  the legs lent, the scaling from the 10-day column (at most 0.000447
  percentage points from the printed columns), one holding period and one
  position per issue, and the sums over every issue are assumptions 6 to 10
  and 12 of `docs/methodology/PROTOTYPE.md`, and the absence of a
  maturity-mismatch adjustment is assumption 11, a scope limit; the support
  matrix states the conditions the user enters, and the methodology
  documents cite Articles 192(3), 196 and 198 and mark unregistered
  sources. The same
  citations are corrected in the `REFERENCE` comments of `CORE_Engine`,
  `CORE_Config` and `SFT_Formulas` and in the template (its README,
  Params and Basel_vs_CRR sheets and the input messages of the cells
  concerned, from `tools/build_template.py` and
  `tests/derivations/prototype/regulatory-tables.json`); the list is in
  `docs/methodology/RULES.md`. No calculation changed: the VBA differs by
  comments only and the template's formulas and values are unchanged.
- CRR Article 120 is registered as a third extract of the same CRR text
  (#371), and the illustrative weights of rated institutions are checked
  against it in `docs/methodology/PARAMETER_CHECK.md`: the twelve
  `INST_CQS*` and `INST_ST_CQS*` weights equal its Tables 1 and 2 (30% for
  credit quality step 2, as in force from 2025-01-01; the earlier 50% is
  described, not implemented, since earlier reporting dates are refused).
  The short-term condition is compared with Article 120(2) and (3): an
  original maturity of three months or less, for every transaction of the
  netting set, without short-term credit assessments. The weights stay
  illustrative, and Articles 114, 121 and 122 and CRE20 stay unregistered.
  The marks that called Article 120 unregistered are corrected in the
  methodology documents, the `REFERENCE` comments of `CORE_Engine` and
  `CORE_Config` and the template (Params, NettingSets, README and
  Basel_vs_CRR); no weight, formula or calculation changed.
- The numerical cases exist (#174): 19 `illustrative-*` fixtures in
  `tests/fixtures/`, each with expected results in `tests/expected/` in the
  `TEST_CASES.md` format. They are the 11 netting sets of the prototype's
  demo portfolio, one fixture each (the BCBS, QCCP and rejected-transaction
  refusals included), and eight more: an over-collateralised netting set
  (E\* floored at 0), single transactions without a master netting
  agreement, the 20 BD holding period and its doubling (Article 285), a
  currency mismatch per currency, the 0% haircut not declared, and a
  reporting date before 2025-01-01. The expected values come only from my
  Python reference, `tests/derivations/sft_reference.py`, in a new fixture
  mode (`--fixtures`, `--write-expected`, `--check`; the gate
  `fixture-expected` fails if an expected file differs from it). Every value
  is `illustrative`: no case validates a rule. The fixture keys of the
  prototype are fixed once in a table of `TEST_CASES.md`, read by
  `tools/fixture_keys.py`. `tools/run_fixtures.py` loads each fixture into
  the template in a headless LibreOffice, runs the engine and compares every
  output with its tolerance (all 204 pass, to the bit); it writes
  `test-results/fixture-run.json`, and runs as a step of the required job
  of `Repository integrity`, which `workflow-invariants` requires. It is
  not Excel evidence. `check_test_cases.py` lets an `invalid` case, and only that
  category, be dated before 2025-01-01, so that the refusal of such a date
  has a case. The placeholder `illustrative-format-example` is removed. No
  VBA or template change: `tools/lo_regression.py` is split into reusable
  functions and still gives the same 118 figures.
- Seventeen more numerical fixtures, one netting set each, cover the edges
  of the supported rules (#175): the residual-maturity bands one day either side of 1, 3, 5 and 10
  years, the edges of credit quality step eligibility (sovereign 4 and 5,
  corporate 3 and 4, unrated institution and corporate debt, securitisation 3
  and 4), the holding period (an override that lengthens, equals or fails to
  shorten, 25 days over the large-netting-set 20, doubling, remargining
  every 5 days, margin lending), the first supported reporting date
  (2025-01-01), the three-month edge of the short-term risk weight (also to a
  clipped month end, and a netting set with one long transaction), the 10%
  threshold of the issue count, and the asset classes not yet exercised
  (gold, equities by listing, securitisations, another asset type). The
  expected values are again my reference's; all 450 outputs of the 36
  fixtures pass in LibreOffice, and changing a band limit, the three-month
  comparison or the issue-count comparison in a copy of the engine makes the
  new cases fail. No VBA or template change; not Excel evidence.
- Function cases and workbook scenarios exist (#175): `tools/run_scenarios.py`
  runs `tests/scenarios/functions.json` (94 calls of the eight `SFT_*`
  functions on the edges of their domains and with Booleans, text, error
  values, empty arrays and overflow, each expected to return a number or a
  worksheet error and never to raise) and `tests/scenarios/workbook.json` (33
  scenarios in which one step damages a loaded fixture, such as a text in a
  market value, a changed header, a missing output sheet or name, and the run
  must list the input error on Checks, withhold what it affects or stop,
  without figures), in a headless LibreOffice, as a second required step of
  `Repository integrity` (`workflow-invariants` requires it). Two more
  fixtures, `no-mna-override-mixed-products` and `no-mna-incomplete-positions`,
  hold the regressions of #141 items 1 and 2. In a scratch copy of the engine,
  reverting the issue-count bound, the Positions condition, the override
  minimum, the size check of the paired arrays or the missing-sheet message
  makes the corresponding case fail; reverting the Boolean check of #141 item
  4 does not, since `IsNumeric(True)` is False in LibreOffice, so that
  regression stays covered by FormulaTest in Excel. No VBA or template change;
  not Excel evidence.
- The outputs of the engine are reconciled with one another (#175):
  `tools/run_scenarios.py` runs every fixture unchanged and checks that
  Positions sums to Results (the currency and issue rows of a netting set under
  a master netting agreement, the transaction rows of one without), that E* follows
  from its terms, that RWA is E\* times the risk weight and the own funds
  requirement RWA times the capital ratio, that the total row is the sum of the
  VALID netting sets and counts them, that the risk weight, RWA and own funds
  headers say "(illustrative)", and that a netting set that is not VALID shows no figure
  and no Positions row, so that nothing withheld reads as 0. All 38 fixtures reconcile;
  adding 1% to the total of E\*, or to the capital ratio used for own funds, in a
  copy of the engine makes them fail.
- Reruns and recovery are tested (#176): `tests/scenarios/lifecycle.json`
  lists six lifecycles, each a document run several times with the inputs
  changed between the runs: a rerun without a change; a valid run, then an
  INCOMPLETE netting set, then the restored inputs; the same through a run that
  stops on a parameter, a run that ends in a VBA error and a damaged header;
  and rows removed from the inputs. Each run is compared with what the design
  says, with an earlier run (a rerun, or restored inputs, gives the same
  Results, Positions, LegCalc and Checks) and with a fresh document given the
  same inputs, so that an earlier run leaves no row, figure or message behind.
  All six pass. The LibreOffice harness had to be changed for this: LibreOffice
  does not honour `UserInterfaceOnly`, so the engine's own clearing of an output
  sheet did nothing there and a second run showed the first run's rows; the
  harness now unprotects the sheets, as Excel lets a macro do. No VBA or template
  change; not Excel evidence.
- A lifecycle suite for Excel exists (#176): `TEST_Lifecycle.RunLifecycleTests`
  in the development workbook runs a run from the default and from a manual
  state, a validation, a clearing, a run that fails for want of the workbook
  name of the Checks table and a run that stops on a regime other than CRR,
  and a rerun, and checks that calculation
  mode, events and screen updating are as they were, that a failed or stopped
  run leaves no result of an earlier run, and that a rerun gives the same
  total and rows. It is in the development manifest and checked statically by
  `test_vba_lifecycle.py`. Run in Excel 16.0 (build 20527, 64-bit) on
  2026-12-06 at `f07605f`: 7 cases, 30 assertions, 0 failures, state restored;
  its evidence is not part of `check_excel_run.py`. No change to the production
  modules or the template.
- The v0.3.0 assurance index exists (#176): `docs/methodology/ASSURANCE.md`
  lists, for each issue of the milestone that assures something (#172, #248,
  #220, #173, #337, #174, #175, #176), what it assures, the pull requests and
  commits behind it, what was run in Excel and what only in LibreOffice, what
  is not validated, and the open findings, among them the Excel suite of
  #176 and #351. Documentation only.
- The LibreOffice harness no longer raises error 13 for a text where a date
  is expected (#351): LibreOffice reads `Not Text Like Pattern`, in
  `CORE_Util.ToSerial`, as `(Not Text) Like Pattern` and fails, VBA reads
  `Not (Text Like Pattern)` and returns "missing". The harness now writes the
  parentheses in its in-memory copy, so a text in the reporting date stops the
  run with "Reporting date missing or not a date." as it does in Excel; the
  scenario of the reporting date and a seventh lifecycle say so, and the
  lifecycle of a failed run now deletes the workbook name of the Checks table
  instead. No VBA or template change.
- `python tools/run_tests.py` runs the gates, the numerical fixtures and the
  scenarios from one command and reads their exit status the same way: 0 pass,
  1 a failure, 2 a suite that could not run (for example without
  LibreOffice), which is never a pass; it prints what was not run, the Excel
  suites. No VBA or template change.

### Fixed

- An ID made only of digits, such as the netting set `00123`, a leg `0001`
  or a 25-digit transaction ID, now stays text on Results, Positions,
  LegCalc, Checks and the two reconciliation sheets (#413). The columns were
  given the text format after the values were written, so a cell still in
  the General format turned `00123` into the number 123 and a long ID into
  a rounded number, and the reconciliation no longer found the row. The
  text format is now set before the values. The scenario
  `output-digit-only-ids` covers it, with two bank files and the new
  `text_ids` expectation; the workbook scenarios are 123.

- Validate inputs stopped by a blocking error, such as a missing reporting
  date, now shows `STOPPED` instead of `VALIDATED` (#411). Its summary on
  Results reads `Last validation <time> STOPPED - see Checks sheet (n
  errors)`. Home and the Dashboard say `STOPPED`, and their state line now
  names Run SFT or Validate inputs. The left header of the printed pages
  says `Validation <time> stopped: no results`. A validation without a
  blocking error still shows `VALIDATED`. The workbook scenarios can now
  press Validate inputs instead of Run SFT (`operation: validate`); two new
  scenarios cover a stopped and a completed validation (122 scenarios).

- The documents and the workbook say what the code does (#409). The counts
  of README, INSTALLATION and ASSURANCE: 22 gates, 120 workbook scenarios,
  144 parameter rows, 87 TestCatalogue tests and 8 cases and 17 assertions of
  the button suite; the status of README, INSTALLATION, CONTRIBUTING and of
  this file: 18 sheets, nine production modules, #173 and #174 delivered,
  v0.3.0 closed and v1.0.0 current; the four groups of the Ribbon; the hand
  checks in Excel at `f69809c` of #342, #365, #366 and #367; the tests of
  the Ribbon in `tool-tests` (there is no `ribbon-template` or
  `ribbon-icons` gate); the architecture waiver of `SFT_Formulas`. The help
  of Checks lists WHAT-IF under INFO, the severity the engine logs. The
  reporting date of Params refuses a date before 1 January 2025, as the
  engine does, with its message; the minimum holding period of repo-style
  transactions cites CRR Art. 224(2)(b). The two diagrams of the README no
  longer show a BCBS regime, a QCCP class or a source outside the register.

- The macro-enabled workbook opens on the K-SFTs tab of the Ribbon instead of
  Excel's Home tab (#342): `M_Ribbon.RibbonOnLoad` selects it, and selects it
  once more three seconds later for an add-in that takes the selection when
  its own tab loads; a new `ThisWorkbook` module cancels that second selection
  when the workbook closes first. `tools/Sync-KSFT-VBA.ps1 -FromTemplate`
  imports the `ThisWorkbook` code without asking, and `-RecordRun` exports it
  with the other modules; `tools/check_excel_run.py` compares only its code,
  since Excel writes its header.
- The amount scale of the two bank sheets showed a whole number with a
  trailing separator (`1,`), from the format `#,##0.##########`; it is now
  General, like the weights of Params, which had the same `0.####` format,
  and the absolute tolerance is centred like the scale and the relative
  tolerance (#365).
- The workflow *Keep milestones issue-only* runs on `pull_request` instead of
  `pull_request_target`, which GitHub blocks by default on public repositories:
  from 2026-12-04 every run of the pull request events ended in a startup
  failure, while the daily scan kept removing milestones. A pull request from
  a fork has a read-only token, so only the scan clears its milestone. The
  gate `workflow-invariants` fixes the event, the fork guard and the
  condition, and its tests break each of them. The workflow's own run on this
  change is its first test.

- Label reconciliation never deletes a label still in use (#277): before
  any change it checks every label planned for deletion against issues and
  pull requests, open or closed, and fails with nothing changed if one is in
  use or its name cannot be queried (a comma). The label summaries render
  names, colours and errors with backticks, pipes or line breaks safely.
- The traffic history no longer lets an older collection, merged after a
  newer one, overwrite the newer one's data when the newer one left the
  values unchanged (#265). `daily.csv` gains `views_observed_at` and
  `clones_observed_at`, and `snapshots.csv` gains `observed_at`: the newest
  collection that reported the values. A collection older than that never
  replaces them; a newer one with identical data records only its
  observation time, so every successful run now adds a commit to
  `traffic-history`. Files in the earlier layouts are read with the
  observation time equal to the collection time and rewritten on the next
  merge, with no stored value changed.
- A run that stops before its parameters are checked no longer ends its
  closing message with an empty "Run class: ." (#220); the run class is
  shown when it is set, and the result line of `RunSFT_Silent` is
  unchanged.

<a id="020"></a>

## [0.2.0] - 2026-10-30

The first release. It holds *v0.1.0 - Repo setup*, the repository
infrastructure, which closed without a release (#13), and *v0.2.0 - Prototype
setup*, the SFT prototype with the robustness fixes of its audit (#131,
#141).

### Added

- `tools/Build-KSFT.cmd` builds an `.xlsm` from
  `src/workbook/SFT_Template.xlsx` and imports the repository's VBA, the
  worksheet and `ThisWorkbook` code included, in one step: Development by
  default (`src/` and `tests/modules/`), or Production. It runs no test and
  records no Excel run (`Record-KSFT-ExcelRun.cmd` does). Not run in Excel yet.

- Three SFT visual references in editable SVG and high-resolution PNG:
  netting-set aggregation, EU CRR uses and exposure calculation formulas
  with supervisory haircut tables. Embedded in the root README with
  methodological scope and prototype limitations (#142). The calculation
  reference also closes the workbook's README sheet, linked from its
  methodology heading. The README sheet is read-only, and its sections
  still expand and collapse (#138).
- A responsive K-SFTs project web page with prototype scope, calculation
  flow, framework artwork, setup resources and validation boundaries;
  Website followed by Wiki in the root README navigation (#155).
- A counterparty credit risk framework diagram in the root README, showing
  the calculator K-SFTs belongs beside, in editable SVG and PNG, shared with
  K-SACCR and K-Risk Engines (#151).
- A K-SFTs banner in the root README, with a reusable 1280 x 640 image
  in `docs/assets/` (#113, #117).
- Governance: the branch model, integration and sync pull requests, review
  of the final head, rulesets on `main`, `release/**` and `v*` tags, and the
  issue rules ([docs/GOVERNANCE.md](docs/GOVERNANCE.md); #1, #12).
- The project boundary, layout, dependency direction and public API boundary
  ([docs/REPOSITORY_STRUCTURE.md](docs/REPOSITORY_STRUCTURE.md); #2).
- Licensing under MPL 2.0, the provenance register and the security policy,
  with private vulnerability reporting on GitHub now that the repository is
  public, and Dependabot security updates, secret scanning, push protection
  and CodeQL code scanning since 2026-10-29
  ([NOTICE.md](NOTICE.md), [SECURITY.md](SECURITY.md),
  [settings evidence](docs/REPOSITORY_SETTINGS_EVIDENCE.md#security-settings);
  #3, #123, #160, #162).
- A portable register of the repository's non-default settings, compared with
  GitHub's documented defaults; custom rulesets are recorded as additions, and
  the repository's own observations stay in a separate evidence snapshot
  ([docs/REPOSITORY_SETTINGS.md](docs/REPOSITORY_SETTINGS.md); #162).
- Source conventions: exported VBA as the source, ASCII only, CRLF checkout,
  the VBA house style, supported hosts and the import and export steps
  ([docs/VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md),
  [INSTALLATION.md](INSTALLATION.md); #4, #20).
- `python tools/check.py`, run locally and by the `Repository integrity`
  workflow on every pull request: tooling tests, label and issue-form
  configuration, the test-case format, static checks of the exported VBA
  source and the workflows ([tools/README.md](tools/README.md); #5, #6).
- Dependabot version updates against the active release branch, one weekly
  grouped pull request each for the SHA-pinned GitHub Actions and, after a
  14-day cooldown, for the hash-locked Python tools in `tools/`; each still
  needs the provenance, hash and platform review of
  [tools/README.md](tools/README.md) (#187).
- A VBA regression harness with a neutral example suite in `tests/modules/`,
  and a procedure and checker for recording an Excel run against its commit.
  On Windows the checker writes the host record itself, and a development
  synchronization exports the modules into the evidence folder. With
  `-RecordRun`, or `tools/Record-KSFT-ExcelRun.cmd`, one command synchronizes,
  runs the suite and checks the run against `HEAD`; double-clicked, the
  launcher first builds a fresh development workbook from the template
  ([INSTALLATION.md](INSTALLATION.md#recording-an-excel-run); #7, #9, #147,
  #149, #168, #189).
- The macro-free workbook template `src/workbook/SFT_Template.xlsx`,
  generated by `tools/build_template.py`, and an optional script that imports
  the repository's VBA into a workbook built from it, with its component
  manifest and the `vba-manifest` gate
  ([INSTALLATION.md](INSTALLATION.md#synchronizing-vba); #102).
- The regulatory basis (the EU CRR, with the Basel Framework as reference),
  registered copies of the texts relied on, and the test-case file format
  ([docs/methodology/](docs/methodology/README.md); #8).
- Onboarding: README, developer setup and contributing guide (#10, #120).
- Issue and pull request forms and an issue-triage check (#11). The check
  reads the required assignee from the issue forms, validates the label
  catalogue with the label synchronizer, and needs an explicit `--repo-name`
  for offline exports (#212).
- Repository traffic history kept beyond GitHub's 14 days
  ([docs/TRAFFIC.md](docs/TRAFFIC.md); #36).
- This changelog and the release procedure ([RELEASING.md](RELEASING.md); #13).
- The SFT prototype, as it is: E\* of each netting set under the Financial
  Collateral Comprehensive Method with supervisory haircuts, its risk weight,
  RWA and own funds, in an 11-sheet workbook template with a demo portfolio,
  whose every input cell explains its entry and refuses typed values outside
  the engine's limits; eight `SFT_*` worksheet functions; an independent Python
  reference and a LibreOffice regression. Tables, the run summary and the
  TestCatalogue lookups are reached through workbook names and header texts,
  not fixed rows and columns (#171). A missing output sheet or header name
  is listed on Checks instead of raised, a netting set that is not VALID has
  no Positions rows, and the worksheet functions return an error value for a
  Boolean, an overflow or an empty array (#141). Every sheet is protected
  without a password, with only the input cells editable, and the text of
  every sheet was checked (#197). It is not the methodology of
  record, and departs from recorded decisions where
  [PROTOTYPE.md](docs/methodology/PROTOTYPE.md) lists it (#131, #135, #145).

### Validation

- The harness and the example suite at `1a6f0f7` were imported, compiled
  and run in Excel 16.0 (build 20430, 64-bit, VBA7) on Windows 11 Enterprise
  25H2. The normal run passed (9 cases, 18 assertions), both failure paths
  ended as documented, and `tools/check_excel_run.py` passed on the evidence
  ([tested environments](INSTALLATION.md#tested-environments); #9).
- On the same host, `tools/Sync-KSFT-VBA.ps1` imported the test modules into
  a workbook built from the template, in development mode, and the example
  suite passed in it (#102).
- The prototype at `fbaee34`, built on the same host with
  `tools/Sync-KSFT-VBA.ps1`, compiled and ran on the demo portfolio: the
  TestCatalogue's 107 checks against the reference and the 25 formula tests
  passed, the example suite passed, and `tools/check_excel_run.py` passed on
  the evidence (#135). The expected values are illustrative: an independent
  implementation of the specification, not published worked examples.
- The prototype at `134656f`, with the fixes of #141 and the protected
  sheets of #197, built from the template and recorded on the same host with
  `tools/Record-KSFT-ExcelRun.cmd` (`check_excel_run.py` PASS): TestCatalogue
  107 of 107, FormulaTest 28 of 28, and every sheet checked after a run and a
  rerun (#138).
- The closeout candidate at `f3346fb`, recorded on the same host with
  `tools/Record-KSFT-ExcelRun.cmd` (`check_excel_run.py` PASS):
  - the demo portfolio gives CRR E\* 21,382,760, RWA 11,371,435 and own funds
    909,715, with 9 of 10 netting sets VALID;
  - BCBS gives E\* 2,097,603, RWA 419,521 and own funds 33,562, with 1 of 1
    VALID;
  - the run reports 1 error and 1 warning, and is REGULATORY. These are the
    LibreOffice figures;
  - TestCatalogue 107 of 107 and FormulaTest 28 of 28 PASS.

  Further checks by hand:
  - `=NA()` pasted into a NettingSets input withholds that netting set, and
    `=NA()` in a Params table key stops the run with an ERROR;
  - the input messages of #145 show, and a row inserted inside a Params table
    keeps its rules;
  - every sheet is protected, with only the input cells editable (#134).

  The template then changed only in the width of Params column D (#219).

### Known limitations

- Excel has been run on one host only; 32-bit Office and other builds are
  untested.
- The calculation is a prototype, not the methodology of record. Its
  departures (a BCBS regime, a QCCP class, the open product, collateral and
  output decisions, formulas not yet checked against the registered copies,
  no test case in the format of TEST_CASES.md, `src/core` modules that touch
  Excel) are left to later milestones
  ([PROTOTYPE.md](docs/methodology/PROTOTYPE.md)).
- There is no production workbook.

[Unreleased]: https://github.com/danielep71/K-SFTs/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/danielep71/K-SFTs/releases/tag/v0.2.0
