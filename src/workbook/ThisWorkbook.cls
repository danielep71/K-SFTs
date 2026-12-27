VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: ThisWorkbook
'------------------------------------------------------------------------------
' PURPOSE
'   Answer the workbook's events: its saving, its closing, its printing and
'   the edits of its sheets.
'
' WHY THIS EXISTS
'   M_Ribbon schedules a second selection of the K-SFTs tab a moment after
'   the workbook opens; Application.OnTime would reopen a workbook closed
'   before it runs, so the closing cancels it. The print areas end at the
'   last filled row only when a sheet prints, as the tables grow and shrink.
'   A change of the reporting currency leaves the FX table on the old one,
'   so the workbook offers to rebase it. A lookup of closing prices still
'   running at a save or a close is stopped, so that no price formula is
'   saved and no timer runs in a closed workbook. The Cover's macro notice,
'   hidden while macros run, is saved shown, for a reader without macros
'   (#423).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Workbook_BeforeSave: M_Main.CancelPriceLookup and
'   M_Main.CoverNoticeBeforeSave.
'   Workbook_AfterSave: M_Main.CoverNoticeAfterSave.
'   Workbook_BeforeClose: M_Main.CancelPriceLookup and
'   M_Ribbon.CancelTabActivation.
'   Workbook_BeforePrint: M_Main.FitPrintAreas.
'   Workbook_SheetChange: M_Main.ReportingCurrencyChanged.
'
' ERROR POLICY
'   None: the procedures they call never raise.
'
' DEPENDENCIES
'   M_Ribbon, M_Main
'
' NOTES
'   A document module: tools/Sync-KSFT-VBA.ps1 replaces its code, which it
'   does without asking for a workbook built from the template.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------


Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)

'
'------------------------------------------------------------------------------
'           SAVE NO FORMULA OF A PRICE LOOKUP, AND THE MACRO NOTICE
'------------------------------------------------------------------------------
' PURPOSE
'   Stop a lookup of closing prices that is still running, putting back
'   the rates it wrote, so that the price formulas are not saved; save the
'   Cover's macro notice shown (#423).
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'A lookup still running
        M_Main.CancelPriceLookup

'------------------------------------------------------------------------------
' SHOW THE NOTICE
'------------------------------------------------------------------------------
    'The notice that macros are disabled, for a reader without them
        M_Main.CoverNoticeBeforeSave

End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)

'
'------------------------------------------------------------------------------
'                         HIDE THE MACRO NOTICE AGAIN
'------------------------------------------------------------------------------
' PURPOSE
'   Hide the Cover's macro notice again after a save that showed it, since
'   macros are running (#423).
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' HIDE THE NOTICE
'------------------------------------------------------------------------------
    'The notice shown for the save
        M_Main.CoverNoticeAfterSave

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)

'
'------------------------------------------------------------------------------
'                    CANCEL WHAT WOULD REOPEN THE WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Cancel the timer of a running lookup of closing prices and the
'   scheduled selection of the K-SFTs tab, which would reopen the workbook
'   if they ran after it closed.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'A lookup still running
        M_Main.CancelPriceLookup
    'The second selection of the tab
        M_Ribbon.CancelTabActivation

End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)

'
'------------------------------------------------------------------------------
'                          PRINT ONLY THE FILLED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   End the print area of the sheets about to print at their last filled
'   row, before the print or the print preview.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIT
'------------------------------------------------------------------------------
    'The print areas of the selected sheets
        M_Main.FitPrintAreas

End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)

'
'------------------------------------------------------------------------------
'                  OFFER THE REBASE OF THE FX TABLE IF NEEDED
'------------------------------------------------------------------------------
' PURPOSE
'   Pass every edit to M_Main.ReportingCurrencyChanged, which offers to
'   rebase the FX table when the reporting currency changed.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'The edit of the reporting currency; any other is left alone at once
        M_Main.ReportingCurrencyChanged Sh, Target

End Sub
