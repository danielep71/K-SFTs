# 📐 Sheet layout standard

Every sheet of the workbook template [`src/workbook/SFT_Template.xlsx`](../src/workbook/SFT_Template.xlsx) follows one layout
([#340](https://github.com/danielep71/K-SFTs/issues/340)). This page states the standard and the inventory of the sheets against it: eighteen at #340, and the Cover
added first by [#423](https://github.com/danielep71/K-SFTs/issues/423).
The measurable part of the standard is in [`tools/sheet-layout.json`](../tools/sheet-layout.json): `tools/build_template.py` reads the sheet
order and the one-page sheets from it, and `tools/check_sheet_layout.py` checks the template against it in the `sheet-layout` gate of
`python tools/check.py`. The check reads the template as XML; how a sheet looks in Excel is checked by hand in the Excel run.

The standard never moves a data column or row: the engine, the tests and the fixtures read fixed cells (for example `NettingSets` C to P
from row 7), and the layout adapts to them, not the reverse.

## Standard

| Item | Standard | Checked |
| --- | --- | --- |
| Sheet order | The Cover; Home; the input sheets; the output sheets; the reconciliation sheets, each bank sheet before its comparison; the test sheets; the reference sheets, README last | yes |
| Tab color | By role: input `BF9000`, output `2E75B6`, test `548235`, cover, home and reference `1F3864` | yes |
| Banner | Rows 1 to 3: the brand band (row 1), the title band with the sheet's buttons (row 2), a spare row (row 3) | buttons by `tools/test_template_buttons.py` |
| Left margin | Column A holds the navigation bar (18 characters), column B the gutter of its hide/show triangle (2 characters), on every sheet ([#341](https://github.com/danielep71/K-SFTs/issues/341)); the content starts in column C | yes |
| Hidden columns | One spare column after the last column of the sheet, every column after it hidden | no |
| Frozen panes | Below the banner (row 3), or below the header when the sheet has one table; after columns A and B and at most two key columns (the identifiers of a row) | yes |
| Zoom and gridlines | 100%, gridlines off | yes |
| Font | Aptos in every cell format | yes |
| Table header | Bold white text, wrapped, with a grey border. Input and reference sheets: 9 pt on `1F3864`; an override that makes a run WHAT-IF or bypasses a table on `C00000`. Output and test sheets: 10 pt on `2E75B6`. No other row is formatted as a header | yes |
| Header row | Where the engine reads it: the rows above it hold the sheet's notes and settings | rows listed in `tools/sheet-layout.json` |
| Input cells | Light yellow (`FFF2CC`), unlocked, with a grey border; every other cell is locked | by `tools/build_template.py`: the fill unlocks a cell |
| Number formats | Dates `yyyy-mm-dd`; amounts `#,##0`, bank figures and tolerances `#,##0.00`; percentages `0.00%` (`0.000%` where a rate has three decimals); counts and integers `0`; a value shown as entered `General` | no |
| Validation messages | Every validated cell has an input message; every rule (a list, a range, a formula) has an error message too | yes |
| Input shading | On NettingSets, Transactions and Params, a value the engine would reject is shaded light red (`FFC7CE`, text `9C0006`) by a conditional format, which also sees a pasted value: a repeated ID or code, a code outside its list, a currency outside the FX table, a value that is not a number, a date or a CQS where one is needed, a leg whose netting set is not on NettingSets. The rules, and the Checks message each matches, are in `tools/input_rules.py` (#372); a rule reads a table of another sheet through a workbook name (`FX_Codes`, `NettingSet_IDs`), since Excel does not open a conditional format that refers to another sheet; every input column the engine reads has a validation | yes, by the `input-rules` gate |
| Printing | Landscape, one page wide; Home, Dashboard and ReconSummary on one page. The print area starts in column C, without the navigation bar and its gutter, and ends at the last filled row and column of the template, or the bottom of a picture; the other sheets repeat their rows down to the table header (the banner, for Params and README) on every page. With macros enabled, every print or print preview first ends the print area of every worksheet at its last row with a value or the bottom of its last picture (`ThisWorkbook.Workbook_BeforePrint`, `M_Main.FitPrintAreas`). Every page has the footer of `tools/sheet-layout.json`, in 8 points: file and sheet on the left, `Page n of N` in the centre, the print date and time on the right (#402). With macros enabled, the same print writes in the left header the state of the last run (`M_Main.PrintHeaderText`): `Reporting date yyyy-mm-dd \| REGULATORY \| Run yyyy-mm-dd hh:mm:ss` (WHAT-IF in place of REGULATORY), or why there are no results (`… stopped: no results`, `Inputs validated …`, `Outputs cleared …`, `No run yet`) | yes, the footer |
| Cover | The first sheet and the one the template opens on, of the role `cover` ([#423](https://github.com/danielep71/K-SFTs/issues/423), [#428](https://github.com/danielep71/K-SFTs/issues/428)), with rules of its own in place of the banner, the margin, the frozen panes, the header rows and the printing above: no banner and no navigation bar (it is listed in the bar's Start section of the other sheets); gridlines and headings off, zoom 100%, no frozen panes; the grid of the owner's cover design: columns A and B of 26 px, columns C to GK of 11 px, rows of 13 px (9.75 pt), the title, subtitle and basis rows taller; a macro notice in row 2 (`Cover_Notice`), hidden by `M_Main.OpenOnCover` when macros run and saved shown; the version label of `VERSION`, the title, the subtitle and the regulatory basis; six key facts on two rows each, formulas of workbook names only, their values in columns P to AX (`Cover_Status`): reporting date, reporting currency, regime, last run, E\* and VALID netting sets; links to Home, the Dashboard and README; *Entity* and *Classification*, the only unlocked cells (`Cover_Entity`, `Cover_Classification`); the mosaic of the design, rows 1 to 86 and columns AZ to GJ, taken cell by cell and kept in `tools/cover-mosaic.txt`. One landscape page A1:GK87, without header or footer. Written by `tools/cover_sheet.py` | yes, the page rules by this gate and the content and the mosaic by `cover_sheet.problems` |
| Protection | Every sheet protected, without a password. The input sheets also allow filtering, sorting and inserting rows; Reconciliation, TransactionReconciliation and Checks allow filtering: a sheet with a filter on its header allows filtering when protected (#373) | protection by this gate, options by `tools/build_template.py` |

## Inventory

The state of each sheet at #340: what differed from the standard, and whether it was fixed or kept.

| Sheet | Role | Header rows | Frozen at | Difference | Outcome |
| --- | --- | --- | --- | --- | --- |
| Cover | cover | none | none | Added by #423, after #340 | Its own rules: see Cover above |
| Home | home | none | C4 | Printed portrait | Fixed: landscape, one page |
| Params | input | 5, 22, 61, 99 | C4 | Headers in 11 pt; printed portrait, not fitted | Fixed: 9 pt like the other input sheets; landscape, one page wide |
| NettingSets | input | 6 | D7 | Printed portrait, not fitted | Fixed |
| Transactions | input | 4 | E5 | Orientation unset, not fitted | Fixed |
| Dashboard | output | 8, 17, 24, C30:F30 | C4 | None | — |
| Results | output | 6 | E7 | Orientation unset, not fitted | Fixed |
| Positions | output | 5 | E6 | Orientation unset, not fitted | Fixed |
| LegCalc | output | 5 | E6 | Orientation unset, not fitted | Fixed |
| Checks | output | 5 | D6 | Orientation unset, not fitted | Fixed |
| BankNettingSets | input | 8 | D9 | Orientation unset, not fitted | Fixed |
| Reconciliation | output | 6 | E7 | Orientation unset, not fitted | Fixed |
| BankTransactions | input | 8 | D9 | Orientation unset, not fitted | Fixed |
| TransactionReconciliation | output | 6 | E7 | Orientation unset, not fitted | Fixed |
| ReconSummary | output | 7, 19, 26, 41, 53, 60 | C4 | None | — |
| TestCatalogue | test | 6 | E7 | Orientation unset, not fitted | Fixed |
| FormulaTest | test | 6 | C7 | Orientation unset, not fitted | Fixed |
| Basel_vs_CRR | reference | 5 | C6 | Orientation unset, not fitted | Fixed |
| README | reference | none | C4 | Orientation unset, not fitted | Fixed |

The departures that the issue listed, and how the standard settles them:

- **Two header fills.** Kept, by role: dark blue on the sheets a user fills in or reads as reference, light blue on the sheets the engine
  writes. The fill tells the two apart at a glance.
- **Three header font sizes.** Settled to two, by role: 9 pt on input and reference sheets, whose headers are long and wrap in narrow input
  columns, and 10 pt on output and test sheets. Params was the only sheet in 11 pt and now uses 9 pt.
- **Header rows at rows 4 to 8.** Kept. The engine, the tests and the fixtures read each table from its row; the rows between the banner and
  the header hold what the sheet needs above its table (the run status of Results, the pass count of TestCatalogue, the settings of the
  bank sheets). Moving a header would
  move data rows, which #340 excludes.
- **A narrow left margin.** Settled by #341: column A is the navigation bar and column B the gutter of its triangle, on every sheet.
- **Freeze panes keeping zero to four columns.** Settled: columns A and B on every sheet, plus at most two key columns where a row is read by
  its identifiers (NettingSets, Transactions and the output tables).
- **Page orientation unset or portrait.** Fixed: every sheet prints landscape, one page wide.
- **Sheet order.** The template already followed the order of the standard; the gate now keeps it. The Cover came first with #423.

## Changing the layout

A change to the layout changes `tools/build_template.py` and, when it changes a measurable item, `tools/sheet-layout.json`; regenerate the
template and run `python tools/check.py`. A new sheet takes a role and a place in a group of `tools/sheet-layout.json`, which fixes its tab
color, header style and position.
