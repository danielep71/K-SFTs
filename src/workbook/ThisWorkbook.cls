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
'   Answer the workbook's events: its closing and its printing.
'
' WHY THIS EXISTS
'   M_Ribbon schedules a second selection of the K-SFTs tab a moment after
'   the workbook opens; Application.OnTime would reopen a workbook closed
'   before it runs, so the closing cancels it. The print areas end at the
'   last filled row only when a sheet prints, as the tables grow and shrink.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Workbook_BeforeClose: M_Ribbon.CancelTabActivation.
'   Workbook_BeforePrint: M_Main.FitPrintAreas.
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
'   2026-12-12
'------------------------------------------------------------------------------


Private Sub Workbook_BeforeClose(Cancel As Boolean)

'
'------------------------------------------------------------------------------
'                    CANCEL WHAT WOULD REOPEN THE WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Cancel the scheduled selection of the K-SFTs tab, which would reopen
'   the workbook if it ran after the workbook closed.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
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
