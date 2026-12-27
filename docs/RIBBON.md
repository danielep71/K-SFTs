# 🎀 K-SFTs Ribbon

The macro-enabled workbook has a tab **K-SFTs** on the Excel Ribbon ([#342](https://github.com/danielep71/K-SFTs/issues/342)).
It holds the commands of the sheet buttons and the sheets of the navigation bar, in four groups. This page is the
contract of the tab: the RibbonX source [`src/workbook/customUI14.xml`](../src/workbook/customUI14.xml), the callbacks of
[`src/workbook/M_Ribbon.bas`](../src/workbook/M_Ribbon.bas) and the tables below must name the same controls;
`tools/test_ribbon_contract.py` checks that they do, and `tools/ribbon_template.py` and `tools/ribbon_icons.py` check the
package; their tests run in the `tool-tests` gate of `python tools/check.py`.

## Layout

| Group | Controls |
| --- | --- |
| Run | **Run SFT** (split button; its menu holds Run SFT and Validate inputs) · **Clear outputs** |
| Bank figures | **Bank figures** (menu: import a bank file into BankNettingSets or BankTransactions, or clear either sheet) |
| Navigate | **Dashboard** · **Go to** (split button: Home, and a menu of every sheet in the sections of the navigation bar) · **Navigation bar** (shows or hides the bar of every sheet) |
| Help | **Sheet help** (the help of the sheet you are on) · **README** · **Checks** |

## Design

- **No logic in the Ribbon.** `RibbonAction` calls the `M_Main` macro of a command, the macro the sheet button calls; each macro keeps its
  protection, busy guard, messages and error handling. `RibbonGoTo` activates a sheet of this workbook, found by its code name, so that a
  renamed sheet tab cannot break an entry. No callback raises to Excel: a failure is reported in a message box.
- **The sheet buttons stay.** The commands on the sheets (Run SFT, Validate inputs, Clear outputs, and Import file and Clear bank figures on the two bank sheets) are kept next to the Ribbon, as
  they work in the macro-free template saved as .xlsm and on the sheet being read. The Ribbon adds no command that the sheets lack, except the sheets themselves
  and **Sheet help**: the Help button that every sheet had repeated it and was removed.
- **No state callbacks.** The controls are always enabled and none shows a state: a macro refused for a reason (an operation is running) says so
  itself. The navigation bar control is a button, as the triangles on the sheets also hide and show the bar and a toggle would then show a stale state.
- **Public API.** The callbacks are a host-only surface, like the `M_Main` macros: they are not listed in [PUBLIC_API.txt](PUBLIC_API.txt), which lists
  `src/modules` only ([REPOSITORY_STRUCTURE.md](REPOSITORY_STRUCTURE.md#-public-api-boundary)). `vba-public-api` still checks that every procedure states its visibility.
- **Opening.** The workbook opens on the K-SFTs tab: `RibbonOnLoad` selects it when the Ribbon loads, and `ActivateRibbonTab` selects it once
  more three seconds later, while the workbook is the active one, for an add-in that takes the selection when its own tab loads (think-cell, for
  example). A tab chosen within those seconds is replaced; one chosen later is left alone. `ThisWorkbook.Workbook_BeforeClose` cancels the second
  selection (`CancelTabActivation`), which would otherwise reopen a workbook closed before it ran.
- **Icons.** Navy tiles with a white glyph, drawn by `tools/ribbon_icons.py` into `src/workbook/ribbon-icons`; the source names an icon as
  `image="sfiGlyphSize"`, and no built-in `imageMso` is used.

## Packaging

The macro-free template `src/workbook/SFT_Template.xlsx` carries the source as its `customUI/customUI14.xml` part, with its icons and relationships;
`tools/build_template.py` embeds them (`tools/ribbon_template.py --write`). Excel keeps the part when the template is saved as .xlsm, so a workbook built
by `tools/Sync-KSFT-VBA.ps1` has the tab. The macros must be imported for the tab to work: opened without them, or with macros disabled, the tab shows
but a click does nothing, and the sheets stay reachable through the navigation bar, whose links need no macro. The production workbook is packaged by [#178](https://github.com/danielep71/K-SFTs/issues/178).

## Commands

Every control that runs an `M_Main` macro, in the order of `RibbonMacro`.

| Control | Label | Macro |
| --- | --- | --- |
| `sfRun` | Run SFT | `RunSFT` |
| `sfRunMenuRun` | Run SFT | `RunSFT` |
| `sfValidateInputs` | Validate inputs | `ValidateInputs` |
| `sfClearOutputs` | Clear outputs | `ClearOutputs` |
| `sfImportBankNettingSets` | BankNettingSets file... | `LoadBankNettingSets` |
| `sfImportBankTransactions` | BankTransactions file... | `LoadBankTransactions` |
| `sfClearBankNettingSets` | Clear BankNettingSets | `ClearBankNettingSets` |
| `sfClearBankTransactions` | Clear BankTransactions | `ClearBankTransactions` |
| `sfNavigationBar` | Navigation bar | `ToggleNavigationBar` |
| `sfHelp` | Sheet help | `ShowSheetHelp` |

## Navigation

Every control that opens a sheet, in the order of `RibbonSheet`. A sheet is named by its code name; the sheets are the 19 of the navigation bar, the Cover among them (#423).

| Control | Label | Sheet |
| --- | --- | --- |
| `sfGoCover` | Cover | `shCover` |
| `sfGo` | Go to | `shHome` |
| `sfGoHome` | Home | `shHome` |
| `sfDashboard` | Dashboard | `shDashboard` |
| `sfGoDashboard` | Dashboard | `shDashboard` |
| `sfHelpReadme` | README | `shReadme` |
| `sfGoREADME` | README | `shReadme` |
| `sfHelpChecks` | Checks | `shChecks` |
| `sfGoChecks` | Checks | `shChecks` |
| `sfGoParams` | Params | `shParams` |
| `sfGoNettingSets` | NettingSets | `shNettingSets` |
| `sfGoTransactions` | Transactions | `shTransactions` |
| `sfGoResults` | Results | `shResults` |
| `sfGoPositions` | Positions | `shPositions` |
| `sfGoLegCalc` | LegCalc | `shLegCalc` |
| `sfGoBankNettingSets` | BankNettingSets | `shBankNettingSets` |
| `sfGoReconciliation` | Reconciliation | `shReconciliation` |
| `sfGoBankTransactions` | BankTransactions | `shBankTransactions` |
| `sfGoTransactionReconciliation` | TransactionReconciliation | `shTransactionReconciliation` |
| `sfGoReconSummary` | ReconSummary | `shReconSummary` |
| `sfGoTestCatalogue` | TestCatalogue | `shTestCatalogue` |
| `sfGoFormulaTest` | FormulaTest | `shFormulaTest` |
| `sfGoBaselvsCRR` | Basel_vs_CRR | `shBaselVsCRR` |
