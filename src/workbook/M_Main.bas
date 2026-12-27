Attribute VB_Name = "M_Main"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_Main
'------------------------------------------------------------------------------
' PURPOSE
'   Provide the macros behind the buttons on the sheets, run each operation
'   with Excel prepared for speed, put Excel back exactly as it was, and
'   report the outcome to the user.
'
' WHY THIS EXISTS
'   The engine calculates and writes the outputs; the sheet buttons need
'   macros around it that prepare Excel for the run, leave Excel as they
'   found it on success and on failure, and tell the user how the operation
'   ended.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Manages:
'     - the four button macros and RunSFT_Silent for automation
'     - the four macros of the bank sheets, which load a bank file or
'       empty the sheet, and LoadBankFile_Silent and ClearBank_Silent for
'       automation
'     - the press of a clicked button: the shape moves 2 pixels down and to
'       the right and changes colour for a moment, then goes back
'     - sheet protection for the user interface only, when the workbook
'       opens and before each operation
'     - capture, preparation and restoration of calculation mode, events
'       and screen updating around each operation
'     - the outcome and failure messages, or the result line in silent mode
'
' ERROR POLICY
'   The primary error is copied before cleanup.
'   Each setting is restored by its own helper, so one failed restoration
'   does not stop the others, and a cleanup failure is reported separately
'   from the primary error. With gSilent False the outcome, or the error,
'   is shown in a message box; with gSilent True an error is raised to the
'   caller, and the outcome is printed to the Immediate window and returned
'   as the result line. Errors in the inputs are not VBA errors: the engine
'   lists them on Checks.
'
' DEPENDENCIES
'   M_Engine for the run and CORE_Engine for its counters; M_Reconcile for
'   the reconciliation with the bank sheets after a completed run and for
'   LoadBankFile and ClearBankFigures, which fill and empty a bank sheet;
'   M_Sheets and CORE_Config for the output sheets and the error numbers.
'
' NOTES
'   The macros must stay visible to the sheet buttons, so this module is not
'   private (no Option Private Module).
'
' PUBLIC SURFACE
'   RunSFT: validate the inputs, calculate and write every output sheet.
'   ValidateInputs: validate only; findings go to the Checks sheet.
'   ClearOutputs: empty every output sheet.
'   ShowSheetHelp: show the help of the active sheet; the Sheet help of the
'   Ribbon calls it. The help opens as soon as the macro has returned
'   (ShowSheetHelpNow, which Excel runs by name), so that the released
'   button is drawn first; in silent mode it is shown at once.
'   PressFeedback: show the press of the shape that was clicked; every
'   button macro calls it first. PressShape and ReleaseShape are its two
'   halves, public so that TEST_Buttons can look at a pressed shape.
'   ToggleNavigationBar: hide the navigation bar of every sheet when it is
'   shown, show it when it is hidden; the two triangles in B1 of every sheet
'   call it.
'   RunSFT_Silent: RunSFT for automation. Returns a machine-readable result
'   line and raises errors instead of showing them.
'   LoadBankNettingSets, LoadBankTransactions: ask for a bank file (CSV,
'   text or Excel) and load it into BankNettingSets or BankTransactions.
'   LoadBankFile_Silent: load a given file into a given bank sheet without
'   any dialog; returns the result line of M_Reconcile.LoadBankFile.
'   ClearBankNettingSets, ClearBankTransactions: empty the bank table of
'   the sheet, with its load cell and its reconciliation, after a
'   confirmation. ClearBank_Silent: the same without one.
'   gSilent: Public flag for silent mode, set by RunSFT_Silent.
'   FitPrintAreas: end the print area of every worksheet at its last
'   filled row and write the header of the last run on its pages;
'   ThisWorkbook.Workbook_BeforePrint calls it. PrintHeaderText: the text
'   of that header, public for the tests.
'   ReportingCurrencyChanged: offer to rebase the FX table when the
'   reporting currency changes; ThisWorkbook.Workbook_SheetChange calls it.
'   RebaseFxTable_Silent: rebase the FX table on a currency without a
'   dialog; returns a result line.
'   DownloadClosingPrices: the Download prices button beside the FX table
'   of Params; writes the closing price of each pair (STOCKHISTORY) or the
'   ECB reference rate as the rates, after a confirmation.
'   PollClosingPrices: reads the closing prices when they come; Excel runs
'   it by name from a timer. CancelPriceLookup: stops a running lookup;
'   ThisWorkbook.Workbook_BeforeSave and Workbook_BeforeClose call it.
'   DownloadClosingPrices_Silent: Download prices without a dialog; returns
'   a result line. EcbRequestUrl and EcbLatestRates: the request to the
'   ECB and the reading of its answer, public for the tests.
'   gTestFault, gTestEcbAnswer: test seams of Download prices.
'   Auto_Open: run by Excel when the workbook opens; protects every sheet
'   for the user interface only and lets the row groups of the README sheet
'   expand and collapse, then shows the Cover without its macro notice.
'   OpenOnCover, CoverNoticeShown, CoverNoticeBeforeSave,
'   CoverNoticeAfterSave: the Cover's macro notice (#423), hidden while
'   macros run and saved shown; ThisWorkbook calls the last two around a
'   save.
'   The sheet buttons call these by name (RunSFT, ValidateInputs,
'   ClearOutputs, ShowSheetHelp, ToggleNavigationBar, LoadBankNettingSets,
'   LoadBankTransactions, ClearBankNettingSets, ClearBankTransactions,
'   DownloadClosingPrices).
'   These macros are not listed in docs/PUBLIC_API.txt.
'
' STATE OWNERSHIP
'   Protects every sheet for the user interface only when the workbook
'   opens and before each operation. Each operation captures calculation
'   mode, events and screen updating, changes them for the run, and
'   restores the captured values on success and on failure. Owns gSilent
'   (messages to the Immediate window instead of message boxes, and errors
'   raised to the caller), the re-entry flag mRunning and the shape that is
'   pressed, with its place and colour (mPressedShape and its companions).
'   Owns the lookup of closing prices (mPriceActive and its companions),
'   which keeps mRunning set until the prices are written or abandoned,
'   and the test seams gTestFault and gTestEcbAnswer.
'
' KNOWN DEVIATION
'   This module calls CORE_Util in src/core directly for its conversions;
'   the repository structure routes src/workbook through the src/modules
'   facade. Its reads of the run counters and totals of CORE_Engine are
'   admitted by the repository structure (#249).
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults. Download prices needs
'   Microsoft 365 for STOCKHISTORY, and MSXML2.XMLHTTP.6.0, late bound, for
'   the one HTTPS request to the ECB data portal.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Operations run by ExecuteOperation
    Private Const OP_RUN                As Long = 1             'Calculate and write every output sheet
    Private Const OP_VALIDATE           As Long = 2             'Validate only
    Private Const OP_CLEAR              As Long = 3             'Clear every output sheet

    'Title of every message box
    Private Const MSG_TITLE             As String = "K-SFTs"    'The project name

    'Shapes of the navigation bar, as tools/navigation_bar.py draws them
    Private Const NAV_GROUP_TOP         As String = "NavBarTop"     'Block of the bar in the frozen rows
    Private Const NAV_GROUP_REST        As String = "NavBar"        'Block of the bar below the frozen rows
    Private Const NAV_TOGGLE_HIDE       As String = "NavBarHide"    'Triangle that hides the bar, shown with it
    Private Const NAV_TOGGLE_SHOW       As String = "NavBarShow"    'Triangle that shows the bar, shown hidden

    'Look of a pressed button: 2 pixels (at 96 dpi) down and to the right, shown briefly
    Private Const PRESS_OFFSET_POINTS   As Double = 1.5         'Distance the shape moves, in points
    Private Const PRESS_HOLD_SECONDS    As Double = 0.12        'Time the shape stays pressed
    Private Const PRESS_REDRAW_SECONDS  As Double = 0.08        'Time Excel gets to draw the released shape

'------------------------------------------------------------------------------
' PUBLIC STATE
'------------------------------------------------------------------------------
    'Switches messages to the Immediate window and errors to the caller
    Public gSilent                      As Boolean              'Silent mode for automation and tests

    'Test seams of Download prices (#397): a fault to inject and the answer of
    'the ECB that stands in for the network; empty outside the tests
    Public gTestFault                   As String               'Fault injected by a test; empty for none
    Public gTestEcbAnswer               As String               'Answer of the ECB with gTestFault "ecb-answer"

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Refuses a second operation while one is in progress
    Private mRunning                    As Boolean              'True while an operation is in progress

    'The shape that is pressed, with what it needs to be put back
    Private mPressedShape               As Object               'Pressed shape; Nothing when none is
    Private mPressedLeft                As Double               'Its Left before the press
    Private mPressedTop                 As Double               'Its Top before the press
    Private mPressedFill                As Long                 'Its fill colour before the press

    'The sheet whose help is shown after the click of Help has returned to Excel
    Private mHelpCodeName               As String               'Code name of the sheet of the click

    'What the reconciliation after the last run says, for its message
    Private mReconMessage               As String               'Lines for the run message; empty for none

    'The lookup of closing prices that Download prices started: the FX table,
    'each row with a pair below its header, what was there before, and the
    'timer that reads the prices (#397)
    Private mPriceActive                As Boolean              'A lookup is running
    Private mPriceWritten               As Boolean              'A rate was written by it
    Private mPriceHeader                As Range                'Header cell of the FX table
    Private mPriceLast                  As Long                 'Currency rows below the header
    Private mPriceCount                 As Long                 'Rows with a pair
    Private mPriceRows()                As Long                 'Their offsets below the header
    Private mPricePairs()               As String               'Their pairs, as EUR/USD
    Private mPriceKept()                As Variant              'Their rates before, as entered (Formula)
    Private mPriceReportRow             As Long                 'Offset of the reporting currency; 0 for none
    Private mPriceReportKept            As Variant              'Its rate before, as entered (Formula)
    Private mPriceKeptDate              As Variant              'FX_PriceDate before
    Private mPriceKeptSource            As Variant              'FX_PriceSource before
    Private mPriceKeptPrint             As Variant              'FX_PriceFingerprint before
    Private mPriceAsOf                  As Variant              'The reporting date asked for
    Private mPriceStartPrint            As String               'The fingerprint of the FX table asked for
    Private mPriceMode                  As Long                 'The calculation mode before
    Private mPriceStarted               As Date                 'When the lookup started
    Private mPriceDeadline              As Date                 'When the wait ends
    Private mPollAt                     As Date                 'When the poll is scheduled; 0 for none
    Private mPollName                   As String               'The procedure the poll runs

    'The Cover's macro notice was hidden when a save began: it is hidden
    'again after the save, or by the restore scheduled for a save that never
    'ends, such as a cancelled Save As (#423)
    Private mNoticeHiddenForSave        As Boolean              'The notice was shown for the save
    Private mNoticeRestoreAt            As Date                 'When the restore is scheduled; 0 for none
    Private mNoticeRestoreName          As String               'The procedure the restore runs


'
'------------------------------------------------------------------------------
'
'                                BUTTON MACROS
'
'------------------------------------------------------------------------------
'

Public Sub RunSFT()

'
'------------------------------------------------------------------------------
'                           RUN THE SFT CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: validate the inputs, calculate E*, RWA and own funds of
'   every netting set, and write Results, Positions, LegCalc and Checks.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs OP_RUN
'   through ExecuteOperation, which protects the sheets,
'   prepares Excel, calculates, restores Excel and reports the outcome.
'
' ERROR POLICY
'   Handled by ExecuteOperation: an error is shown in a message box, or
'   raised to the caller while gSilent is True.
'
' DEPENDENCIES
'   PressFeedback, ExecuteOperation
'
' NOTES
'   The result line of ExecuteOperation is discarded here; RunSFT_Silent
'   returns it.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then calculate and write every output sheet
        PressFeedback
        ExecuteOperation OP_RUN

End Sub

Public Function RunSFT_Silent() As String

'
'------------------------------------------------------------------------------
'                       RUN THE SFT CALCULATION SILENTLY
'------------------------------------------------------------------------------
' PURPOSE
'   RunSFT for automation: no message box; the outcome is returned.
'
' WHY THIS EXISTS
'   Automation and tests need a machine-readable result line and errors
'   raised to them instead of message boxes.
'
' INPUTS
'   None
'
' RETURNS
'   A result line: "OK" or "STOPPED", then the run class, the error and
'   warning counts and the totals per regime, separated by " | ".
'
' BEHAVIOR
'   Saves gSilent and sets it to True, runs OP_RUN through
'   ExecuteOperation, restores gSilent and returns the result line. On an
'   error it restores gSilent and raises the error again.
'
' ERROR POLICY
'   Raises the primary error, or ERR_CLEANUP_FAILED, to the caller.
'
' DEPENDENCIES
'   ExecuteOperation
'
' NOTES
'   The error is raised again with its own number, source and description.
'
' STATE OWNERSHIP
'   Sets gSilent for the operation and restores its previous value.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.RunSFT_Silent"

    Dim SavedSilent             As Boolean      'gSilent before the call
    Dim ErrNumber               As Long         'Primary error number
    Dim ErrSource               As String       'Primary error source
    Dim ErrText                 As String       'Primary error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the caller's silent flag and switch to silent mode
        SavedSilent = gSilent
        gSilent = True
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run the calculation and return its result line
        RunSFT_Silent = ExecuteOperation(OP_RUN)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Capture the primary error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrText = Err.Description
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Raise the primary error again, unchanged
        Err.Raise ErrNumber, ErrSource, ErrText

End Function

Public Sub ValidateInputs()

'
'------------------------------------------------------------------------------
'                             VALIDATE THE INPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: check the inputs and list the findings on Checks, without
'   calculating; the other output sheets are cleared.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs OP_VALIDATE
'   through ExecuteOperation, which protects the sheets,
'   prepares Excel, validates, restores Excel and reports the outcome.
'
' ERROR POLICY
'   Handled by ExecuteOperation: an error is shown in a message box, or
'   raised to the caller while gSilent is True.
'
' DEPENDENCIES
'   PressFeedback, ExecuteOperation
'
' NOTES
'   None
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then validate the inputs only
        PressFeedback
        ExecuteOperation OP_VALIDATE

End Sub

Public Sub ClearOutputs()

'
'------------------------------------------------------------------------------
'                           CLEAR THE OUTPUT SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: empty every output sheet.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs OP_CLEAR
'   through ExecuteOperation, which protects the sheets,
'   prepares Excel, clears the outputs, restores Excel and reports the
'   outcome.
'
' ERROR POLICY
'   Handled by ExecuteOperation: an error is shown in a message box, or
'   raised to the caller while gSilent is True.
'
' DEPENDENCIES
'   PressFeedback, ExecuteOperation
'
' NOTES
'   None
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then empty every output sheet
        PressFeedback
        ExecuteOperation OP_CLEAR

End Sub

Public Sub LoadBankNettingSets()

'
'------------------------------------------------------------------------------
'                     LOAD A BANK FILE INTO BANKNETTINGSETS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: ask for a bank file and load its figures into
'   BankNettingSets.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name (#366).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs
'   LoadBankInteractive for BankNettingSets.
'
' ERROR POLICY
'   Handled by LoadBank: an error is shown in a message box.
'
' DEPENDENCIES
'   PressFeedback, LoadBankInteractive
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then ask for the file and load it
        PressFeedback
        LoadBankInteractive SH_BANKNS

End Sub

Public Sub LoadBankTransactions()

'
'------------------------------------------------------------------------------
'                    LOAD A BANK FILE INTO BANKTRANSACTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: ask for a bank file and load its figures into
'   BankTransactions.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name (#366).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs
'   LoadBankInteractive for BankTransactions.
'
' ERROR POLICY
'   Handled by LoadBank: an error is shown in a message box.
'
' DEPENDENCIES
'   PressFeedback, LoadBankInteractive
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then ask for the file and load it
        PressFeedback
        LoadBankInteractive SH_BANKTX

End Sub

Public Function LoadBankFile_Silent( _
    ByVal SheetName As String, _
    ByVal FilePath As String) As String
'
'------------------------------------------------------------------------------
'                      LOAD A BANK FILE WITHOUT A MESSAGE
'------------------------------------------------------------------------------
' PURPOSE
'   Load a bank file into a bank sheet without asking or showing
'   anything, and return the result line; for automation and tests.
'
' WHY THIS EXISTS
'   The load must be testable without a file dialog or a message box.
'
' INPUTS
'   SheetName
'     BankNettingSets or BankTransactions.
'
'   FilePath
'     The file to load.
'
' RETURNS
'   The result line of M_Reconcile.LoadBankFile: "LOADED | ...",
'   "REFUSED | ..." or "CANCELLED | ...".
'
' BEHAVIOR
'   Switches to silent mode, runs LoadBank without confirmation, and
'   restores the caller's silent flag.
'
' ERROR POLICY
'   Unexpected errors are raised to the caller unchanged, after the
'   silent flag is restored.
'
' DEPENDENCIES
'   LoadBank
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.LoadBankFile_Silent"

    Dim SavedSilent             As Boolean      'gSilent before the call
    Dim ErrNumber               As Long         'Primary error number
    Dim ErrSource               As String       'Primary error source
    Dim ErrText                 As String       'Primary error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the caller's silent flag and switch to silent mode
        SavedSilent = gSilent
        gSilent = True
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' LOAD
'------------------------------------------------------------------------------
    'Load without asking and return the result line
        LoadBankFile_Silent = LoadBank(SheetName, FilePath, False)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Exit before the error handler
        Exit Function

Failed:
    'Capture the primary error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrText = Err.Description
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Raise the primary error again, unchanged
        Err.Raise ErrNumber, ErrSource, ErrText

End Function

Public Sub ClearBankNettingSets()

'
'------------------------------------------------------------------------------
'                  EMPTY THE BANK FIGURES OF BANKNETTINGSETS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: after a confirmation, empty the bank table of
'   BankNettingSets, its load cell and its reconciliation.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name (#366).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs
'   ClearBankInteractive for BankNettingSets.
'
' ERROR POLICY
'   Handled by LoadBank: an error is shown in a message box.
'
' DEPENDENCIES
'   PressFeedback, ClearBankInteractive
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then ask and empty the sheet
        PressFeedback
        ClearBankInteractive SH_BANKNS

End Sub

Public Sub ClearBankTransactions()

'
'------------------------------------------------------------------------------
'                  EMPTY THE BANK FIGURES OF BANKTRANSACTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: after a confirmation, empty the bank table of
'   BankTransactions, its load cell and its reconciliation.
'
' WHY THIS EXISTS
'   A sheet button calls this macro by name (#366).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the press of the button with PressFeedback, then runs
'   ClearBankInteractive for BankTransactions.
'
' ERROR POLICY
'   Handled by LoadBank: an error is shown in a message box.
'
' DEPENDENCIES
'   PressFeedback, ClearBankInteractive
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Show the press of the button, then ask and empty the sheet
        PressFeedback
        ClearBankInteractive SH_BANKTX

End Sub

Public Function ClearBank_Silent( _
    ByVal SheetName As String) As String
'
'------------------------------------------------------------------------------
'                     EMPTY A BANK SHEET WITHOUT A MESSAGE
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the bank table of a bank sheet without asking or showing
'   anything, and return the result line; for automation and tests.
'
' WHY THIS EXISTS
'   The clearing must be testable without a message box.
'
' INPUTS
'   SheetName
'     BankNettingSets or BankTransactions.
'
' RETURNS
'   The result line of M_Reconcile.ClearBankFigures: "CLEARED | ...",
'   "REFUSED | ..." or "CANCELLED | ...".
'
' BEHAVIOR
'   Switches to silent mode, runs LoadBank with no file and without
'   confirmation, and restores the caller's silent flag.
'
' ERROR POLICY
'   Unexpected errors are raised to the caller unchanged, after the
'   silent flag is restored.
'
' DEPENDENCIES
'   LoadBank
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ClearBank_Silent"

    Dim SavedSilent             As Boolean      'gSilent before the call
    Dim ErrNumber               As Long         'Primary error number
    Dim ErrSource               As String       'Primary error source
    Dim ErrText                 As String       'Primary error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the caller's silent flag and switch to silent mode
        SavedSilent = gSilent
        gSilent = True
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Empty the sheet without asking and return the result line
        ClearBank_Silent = LoadBank(SheetName, vbNullString, False)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Exit before the error handler
        Exit Function

Failed:
    'Capture the primary error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrText = Err.Description
    'Restore the caller's silent flag
        gSilent = SavedSilent
    'Raise the primary error again, unchanged
        Err.Raise ErrNumber, ErrSource, ErrText

End Function

Private Sub LoadBankInteractive( _
    ByVal SheetName As String)
'
'------------------------------------------------------------------------------
'                     ASK FOR A BANK FILE AND REPORT ITS LOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Ask for the file, load it with confirmation and show what happened.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ChosenFile              As Variant      'The file, or False when cancelled
    Dim Outcome                 As String       'Result line of the load
    Dim Message                 As String       'Its message, after the last field separator

'------------------------------------------------------------------------------
' LOAD
'------------------------------------------------------------------------------
    'Ask for the file; a cancelled dialog changes nothing
        ChosenFile = Application.GetOpenFilename( _
            "Bank files (*.csv;*.txt;*.xlsx;*.xlsm;*.xls),*.csv;*.txt;*.xlsx;*.xlsm;*.xls", , _
            "Load a bank file into " & SheetName)
        If VarType(ChosenFile) = vbBoolean Then
            Exit Sub
        End If
    'Load it, asking before the figures on the sheet are replaced
        Outcome = LoadBank(SheetName, VBA.CStr(ChosenFile), True)
        If VBA.Len(Outcome) = 0 Then
            Exit Sub
        End If
    'Show the message of the result line
        Message = VBA.Mid$(Outcome, VBA.InStrRev(Outcome, " | ", -1, vbBinaryCompare) + 3)
        If VBA.Left$(Outcome, 6) = "LOADED" Then
            ThisWorkbook.Worksheets(SheetName).Activate
            Notify Message, IIf(VBA.InStr(1, Outcome, "| 0 rejected", vbBinaryCompare) > 0, vbInformation, _
                vbExclamation)
        ElseIf VBA.Left$(Outcome, 7) = "REFUSED" Then
            Notify Message, vbExclamation
        End If

End Sub

Private Sub ClearBankInteractive( _
    ByVal SheetName As String)
'
'------------------------------------------------------------------------------
'                    EMPTY A BANK SHEET AND REPORT WHAT WAS DONE
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the bank table of a sheet, after a confirmation, and show what
'   happened.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Outcome                 As String       'Result line of the clearing

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Empty the sheet, asking first when it holds figures
        Outcome = LoadBank(SheetName, vbNullString, True)
    'Show the message of the result line; a cancelled clearing says nothing
        If VBA.Left$(Outcome, 7) = "CLEARED" Then
            Notify VBA.Mid$(Outcome, 11), vbInformation
        ElseIf VBA.Left$(Outcome, 7) = "REFUSED" Then
            Notify VBA.Mid$(Outcome, 11), vbExclamation
        End If

End Sub

Private Function LoadBank( _
    ByVal SheetName As String, _
    ByVal FilePath As String, _
    ByVal Confirm As Boolean) As String
'
'------------------------------------------------------------------------------
'                        LOAD A BANK FILE AS AN OPERATION
'------------------------------------------------------------------------------
' PURPOSE
'   Run M_Reconcile.LoadBankFile, or M_Reconcile.ClearBankFigures when no
'   file is given, as an operation: one at a time, with the sheets
'   protected for the user interface only and Excel's settings restored.
'
' WHY THIS EXISTS
'   A load writes a bank sheet, Checks and a reconciliation sheet, as a
'   run does, and needs the same guard.
'
' INPUTS
'   SheetName, FilePath, Confirm
'     As M_Reconcile.LoadBankFile; an empty FilePath empties the sheet
'     instead (M_Reconcile.ClearBankFigures).
'
' RETURNS
'   Its result line; empty when another operation is running or an error
'   was reported.
'
' BEHAVIOR
'   Refuses a second operation, protects the sheets, switches screen
'   updating and events off, loads; in manual calculation mode recalculates
'   ReconSummary, the Dashboard and Home; restores the settings.
'
' ERROR POLICY
'   An error is reported by ReportFailure: a message box, or raised while
'   gSilent is True.
'
' DEPENDENCIES
'   ProtectSheets, RefreshSummaries, RestoreSettings, ReportFailure,
'   M_Reconcile.LoadBankFile, M_Reconcile.ClearBankFigures
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.LoadBank"

    Dim SavedCalculation        As XlCalculation    'Calculation mode before the load
    Dim SavedEvents             As Boolean          'EnableEvents before the load
    Dim SavedScreen             As Boolean          'ScreenUpdating before the load
    Dim StateCaptured           As Boolean          'True once all three were read
    Dim ErrorNumber             As Long             'Primary error number; 0 for none
    Dim ErrorSource             As String           'Primary error source
    Dim ErrorDescription        As String           'Primary error description
    Dim CleanupDetails          As String           'Restoration failures; empty when all restored

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Refuse a second operation while one is in progress
        If mRunning Then
            ReportFailure ERR_RUN_ACTIVE, PROC_NAME, "An SFT operation is already running.", vbNullString
            Exit Function
        End If
        mRunning = True
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' LOAD
'------------------------------------------------------------------------------
    'Protect the sheets for the user interface only, so that they can be written
        ProtectSheets
    'Capture and change the settings the load needs
        SavedCalculation = Application.Calculation
        SavedEvents = Application.EnableEvents
        SavedScreen = Application.ScreenUpdating
        StateCaptured = True
        Application.ScreenUpdating = False
        Application.EnableEvents = False
    'Load the file, or empty the sheet when no file is given
        If VBA.Len(FilePath) = 0 Then
            LoadBank = M_Reconcile.ClearBankFigures(SheetName, Confirm)
        Else
            LoadBank = M_Reconcile.LoadBankFile(SheetName, FilePath, Confirm)
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanUp:
    'Restore normal error handling and Excel's settings; in manual calculation
    'mode the formula-only summaries are brought up to date first
        On Error GoTo 0
        If StateCaptured Then
            If SavedCalculation = xlCalculationManual Then
                RefreshSummaries
            End If
            CleanupDetails = RestoreSettings(SavedCalculation, SavedEvents, SavedScreen)
        End If
    'Allow the next operation
        mRunning = False
    'Report an error
        If ErrorNumber <> 0 Then
            LoadBank = vbNullString
            ReportFailure ErrorNumber, ErrorSource, ErrorDescription, CleanupDetails
        End If
    'Exit before the error handler
        Exit Function

Failed:
    'Capture the primary error
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Restore Excel and report through the clean exit
        Resume CleanUp

End Function

Public Sub ShowSheetHelp()

'
'------------------------------------------------------------------------------
'                         SHOW THE HELP OF THE SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Ribbon macro: show what the active sheet is for, how to fill or read it
'   and its rules.
'
' WHY THIS EXISTS
'   The Sheet help of the Ribbon calls it, so that the explanation of a sheet
'   is one click away and takes no room above its table.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Shows the press of the clicked shape, if any (PressFeedback)
'   - In silent mode shows the help of the active sheet at once
'   - Otherwise notes the code name of the active sheet and has Excel run
'     ShowSheetHelpNow as soon as this macro has returned, so that Excel has
'     drawn the sheet before the message box opens over it
'
' ERROR POLICY
'   An error is reported in a message box, never raised: the macro runs from
'   the Ribbon. If the help cannot be scheduled it is shown at once.
'
' DEPENDENCIES
'   PressFeedback, ShowHelpOf, ShowSheetHelpNow; Application.OnTime
'
' NOTES
'   One macro for every sheet; a sheet joins it by a Case of SheetHelpText.
'   A message box shows about 1,000 characters, which
'   tools/test_sheet_help.py checks for every text. A message box opened
'   inside the macro that moved the button stayed over a button still drawn
'   pressed, whatever the redraw requested before it.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeName            As String       'Code name of the active sheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any error in a message box through ShowHelpOf; a failure here shows the help at once
        On Error GoTo ShowAtOnce

'------------------------------------------------------------------------------
' SHOW THE HELP
'------------------------------------------------------------------------------
    'Show the press of the button
        PressFeedback
        CodeName = ActiveSheet.CodeName
    'In silent mode, or when Excel cannot be asked to wait, show the help now
        If gSilent Then
            ShowHelpOf CodeName
        Else
            mHelpCodeName = CodeName
            Application.OnTime Now, "'" & VBA.Replace(ThisWorkbook.Name, "'", "''", 1, -1, vbBinaryCompare) & _
                "'!ShowSheetHelpNow"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ShowAtOnce:
    'The help is shown even when the press or the scheduling failed
        On Error Resume Next
        ShowHelpOf ActiveSheet.CodeName

End Sub

Public Sub ShowSheetHelpNow()

'
'------------------------------------------------------------------------------
'                  SHOW THE HELP OF THE SHEET THAT WAS CLICKED
'------------------------------------------------------------------------------
' PURPOSE
'   Show the help of the sheet noted by ShowSheetHelp.
'
' WHY THIS EXISTS
'   Excel runs it after ShowSheetHelp has returned, so that Excel has drawn
'   the sheet again before the message box opens.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the help of the sheet whose code name ShowSheetHelp stored, and
'   forgets it. Does nothing when no sheet is waiting.
'
' ERROR POLICY
'   As ShowHelpOf: an error is reported in a message box, never raised.
'
' DEPENDENCIES
'   ShowHelpOf
'
' NOTES
'   It is public only because Application.OnTime runs a macro by name; it is
'   not a button macro.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeName            As String       'Code name of the sheet that was clicked

'------------------------------------------------------------------------------
' SHOW THE HELP
'------------------------------------------------------------------------------
    'Take the code name and forget it, so that a second call shows nothing
        CodeName = mHelpCodeName
        mHelpCodeName = vbNullString
    'Show the help of that sheet
        If VBA.LenB(CodeName) > 0 Then ShowHelpOf CodeName

End Sub

Private Sub ShowHelpOf( _
    ByVal CodeName As String)

'
'------------------------------------------------------------------------------
'                      SHOW THE HELP OF A SHEET BY CODE NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Show the help text of the sheet with this code name, with the name of the
'   sheet on the first line, or say that the sheet has no help yet.
'
' WHY THIS EXISTS
'   The help is shown at once in silent mode and later after a click, from
'   the same text and in the same way.
'
' INPUTS
'   CodeName
'     Code name of the sheet (shHome ... shReadme).
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the sheet by code name (the active sheet when none has it), reads
'   its text from SheetHelpText and shows it through Notify.
'
' ERROR POLICY
'   An error is reported in a message box, never raised. In silent mode the
'   text goes to the Immediate window.
'
' DEPENDENCIES
'   SheetHelpText, Notify
'
' NOTES
'   None
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Main.ShowHelpOf"

    Dim Sheet               As Object       'The sheet
    Dim Candidate           As Object       'Each sheet of the workbook
    Dim HelpText            As String       'Its help
    Dim ErrorNumber         As Long         'Error number captured in the handler
    Dim ErrorDescription    As String       'Error text captured in the handler

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any error in a message box
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' SHOW THE HELP
'------------------------------------------------------------------------------
    'Find the sheet by its code name, the active sheet when none has it
        For Each Candidate In ThisWorkbook.Worksheets
            If VBA.StrComp(Candidate.CodeName, CodeName, vbBinaryCompare) = 0 Then
                Set Sheet = Candidate
                Exit For
            End If
        Next Candidate
        If Sheet Is Nothing Then Set Sheet = ActiveSheet
    'The help of the sheet, by its code name
        HelpText = SheetHelpText(Sheet.CodeName)
        If VBA.Len(HelpText) = 0 Then
            HelpText = "There is no help for this sheet yet."
        End If
    'Show it with the name of the sheet
        Notify "Help - " & Sheet.Name & vbLf & vbLf & HelpText, vbInformation

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the sheets
        Set Candidate = Nothing
        Set Sheet = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the sheets
        Set Candidate = Nothing
        Set Sheet = Nothing
    'Report it, as a button macro must not stop with an error
        Notify "The help could not be shown (" & PROC_NAME & ", error " & ErrorNumber & "): " & _
            ErrorDescription, vbExclamation

End Sub

Private Function SheetHelpText( _
    ByVal CodeName As String) _
    As String
'
'------------------------------------------------------------------------------
'                        GIVE THE HELP TEXT OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Return the help of the sheet with this code name, or an empty text for
'   a sheet without one.
'
' WHY THIS EXISTS
'   The help of every sheet in one place, which ShowSheetHelp reads and a
'   test checks.
'
' INPUTS
'   CodeName
'     The code name of the sheet, such as shParams
'
' RETURNS
'   The help, paragraphs separated by blank lines; an empty text for a
'   sheet without one.
'
' BEHAVIOR
'   - Builds the text of the sheet's Case, paragraph by paragraph
'
' ERROR POLICY
'   None: nothing it does can raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   One Case per sheet, every sheet of the template. Each text stays under
'   1,000 characters, which tools/test_sheet_help.py checks.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Text    As String       'The help being built

'------------------------------------------------------------------------------
' BUILD THE TEXT
'------------------------------------------------------------------------------
    'The text of the sheet, paragraph by paragraph
        Select Case CodeName
            Case "shCover"
                Text = "The front page: the version, the reporting date, the currency and the " & _
                    "regime of Params, and the state of the last run with its E* and VALID " & _
                    "netting sets, read from Home and the Dashboard. Nothing here is calculated " & _
                    "by a run; the figures follow the sheets they come from."
                Text = Text & vbLf & vbLf & "Entity and Classification are free text for the " & _
                    "printout; the run does not read them, so changing them leaves the results " & _
                    "current. The links open Home, the Dashboard and README, with or without " & _
                    "macros."
                Text = Text & vbLf & vbLf & "The yellow line at the top shows only while macros are " & _
                    "disabled: with macros enabled the workbook hides it when it opens."
            Case "shHome"
                Text = "The start page: what K-SFTs calculates and what it refuses, the " & _
                    "steps of a run, each with a link to its sheet, and the state of the " & _
                    "workbook."
                Text = Text & vbLf & "- Last run: NOT RUN, COMPLETED, STOPPED (Run SFT or " & _
                    "Validate inputs stopped), VALIDATED (Validate inputs cleared the " & _
                    "outputs) or CLEARED, with the summary line " & _
                    "of Results, the netting sets by status and the errors and warnings on " & _
                    "Checks."
                Text = Text & vbLf & vbLf & "Formulas only: no macro writes this sheet."
            Case "shParams"
                Text = "The parameters of a run, each read through the workbook name " & _
                    "equal to its code in column C."
                Text = Text & vbLf & "- Yellow cells are inputs: the reporting date and " & _
                    "currency, Regime (CRR, the only one), days per year, the holding periods, " & _
                    "the FX and non-eligible haircuts, the netting weights and N threshold, the " & _
                    "capital ratio."
                Text = Text & vbLf & "- Below them: the supervisory haircut table (H10, " & _
                    "10 business days), the risk-weight table and the FX rates (units of " & _
                    "each currency per 1 unit of the reporting currency, as the market " & _
                    "quotes them: EUR/USD 1.16 is 1.16 with EUR)."
                Text = Text & vbLf & "- Download prices, beside the FX rates, writes the " & _
                    "closing price of each pair (Microsoft 365) or the ECB reference rate of " & _
                    "the reporting date, as chosen on its left; the date and source show " & _
                    "on its right, and every run records them, or Manual."
                Text = Text & vbLf & "- A value that differs from the regulatory " & _
                    "parameter set makes the run WHAT-IF; Checks lists each difference."
                Text = Text & vbLf & vbLf & "The sheet is protected: only the yellow " & _
                    "values and the rows of the three tables can be changed."
            Case "shNettingSets"
                Text = "One row per netting set: counterparty, eligible master netting " & _
                    "agreement, settlement currency, exposure class, CQS or SCRA grade and " & _
                    "remargining frequency."
                Text = Text & vbLf & "- Master netting agreement Y: all its transactions " & _
                    "are netted; N: each one is calculated on its own."
                Text = Text & vbLf & "- The >5,000 trades and margin-dispute flags and " & _
                    "the optional holding-period override set the holding period; the 0% haircut " & _
                    "declaration and the risk-weight and regime overrides are optional."
                Text = Text & vbLf & "- Netting-set IDs are unique; transactions name " & _
                    "them."
                Text = Text & vbLf & vbLf & "Each column has an input message with its " & _
                    "rules. Run SFT and Validate inputs report every invalid field on Checks."
            Case "shTransactions"
                Text = "One row per leg. A leg is cash or one security issue the bank " & _
                    "lent, sold or posted (LENT, E) or borrowed, bought or received (RECEIVED, " & _
                    "C)."
                Text = Text & vbLf & "- Legs sharing a Transaction ID form one " & _
                    "transaction, with at least one leg LENT and one RECEIVED, and repeat its " & _
                    "netting set, type, start and maturity dates."
                Text = Text & vbLf & "- A reverse repo is cash LENT and securities " & _
                    "RECEIVED; a repo is securities LENT and cash RECEIVED."
                Text = Text & vbLf & "- Every non-cash leg names its Issue ID. Amounts " & _
                    "can be in any currency of the FX table."
                Text = Text & vbLf & vbLf & "Run SFT and Validate inputs report every " & _
                    "invalid field on Checks."
            Case "shDashboard"
                Text = "The last run on one page: netting sets by status, E* of the " & _
                    "VALID netting sets, E* by regime and by counterparty class, the ten " & _
                    "largest netting sets, the checks by severity and the reconciliation."
                Text = Text & vbLf & "- A withheld netting set (INVALID, INCOMPLETE) is " & _
                    "counted beside each total, never added to it."
                Text = Text & vbLf & "- Without a completed run no figure shows, and the " & _
                    "line under the state says why."
                Text = Text & vbLf & "- RWA and the own funds requirement are illustrative, " & _
                    "as on Results."
                Text = Text & vbLf & vbLf & "Formulas only: every figure is read from " & _
                    "Results, Checks and the reconciliation sheets. It prints on one page."
            Case "shResults"
                Text = "E* per netting set, with the illustrative risk weight, RWA and " & _
                    "own funds, and TOTAL CRR over the VALID netting sets."
                Text = Text & vbLf & vbLf & "A netting set that is INVALID or INCOMPLETE " & _
                    "is shaded and its E* is withheld: Checks says why."
                Text = Text & vbLf & "- Run SFT validates the inputs, calculates and " & _
                    "rebuilds the output sheets."
                Text = Text & vbLf & "- Validate inputs runs the checks only and clears " & _
                    "the other output sheets."
                Text = Text & vbLf & "- Clear outputs empties the output sheets."
            Case "shPositions"
                Text = "Per VALID netting set: with netting, one row per security issue " & _
                    "(E_s, H_s, counted in N) and per currency (FX term); without netting, one " & _
                    "row per transaction. Written by Run SFT."
            Case "shLegCalc"
                Text = "Every leg with its haircut key, eligibility, residual maturity, " & _
                    "H10, holding period, scale, H, Hfx and adjusted value. A leg that is " & _
                    "excluded shows the reason in Messages. Written by Run SFT."
            Case "shChecks"
                Text = "Every finding of a run, each with the sheet and row concerned."
                Text = Text & vbLf & "- ERROR: input rejected; the netting set's E* is " & _
                    "withheld, or the run stops."
                Text = Text & vbLf & "- WARNING: accepted with an assumption."
                Text = Text & vbLf & "- INFO: information only, including each difference " & _
                    "from the regulatory parameter set (WHAT-IF)."
                Text = Text & vbLf & vbLf & "Written by Run SFT and Validate inputs."
            Case "shBankNettingSets"
                Text = "The bank's own figures per netting set, compared with Results " & _
                    "after each Run SFT on Reconciliation."
                Text = Text & vbLf & "- Amount scale: units per bank amount (1 = units, " & _
                    "1000 = thousands). A figure matches when its difference is within the " & _
                    "absolute or the relative tolerance."
                Text = Text & vbLf & "- Import file loads a CSV, text or Excel file whose " & _
                    "headers are those of the table; Clear bank figures empties the table. The " & _
                    "cell above the table says what was loaded."
                Text = Text & vbLf & "- One row per NettingSetID. Fill only the figures " & _
                    "the bank supplies: a blank figure is not compared, never read as zero. N " & _
                    "is a count and is not scaled."
                Text = Text & vbLf & "- A margin balance cannot be entered on its own: " & _
                    "enter it on Transactions as a cash leg of a transaction of its netting set " & _
                    "(posted: LENT, in E; received: RECEIVED, in C)."
                Text = Text & vbLf & vbLf & "A comparison is a reference, not a validation: " & _
                    "agreement does not show that either side is right."
            Case "shReconciliation"
                Text = "The bank netting sets against Results, one row per figure: MATCH " & _
                    "or DIFFERENCE, NOT APPLICABLE when Results has no such figure, or the " & _
                    "reason the netting set is not compared (MISSING IN CALCULATOR, NOT IN BANK " & _
                    "FILE, DUPLICATE, WITHHELD, INVALID INPUT)."
                Text = Text & vbLf & "- Difference = |calculator - bank|; relative " & _
                    "difference = (calculator - bank) / |bank|."
                Text = Text & vbLf & "- Written by Run SFT; every operation empties it " & _
                    "first. Filter the header to select rows: ReconSummary follows the filter."
            Case "shBankTransactions"
                Text = "The bank's own figures per transaction, compared with the " & _
                    "calculator after each Run SFT on TransactionReconciliation."
                Text = Text & vbLf & "- One row per TransactionID. NettingSetID is " & _
                    "optional; when given it must be the netting set of the transaction's legs."
                Text = Text & vbLf & "- E x (1 + H), C x (1 - H - Hfx) and E* exist per " & _
                    "transaction only without netting; under a master netting agreement they are " & _
                    "NOT APPLICABLE."
                Text = Text & vbLf & "- The amount scale, the tolerances, Import file and " & _
                    "Clear bank figures work as on BankNettingSets; a blank figure is not compared."
            Case "shTransactionReconciliation"
                Text = "The bank transactions against the calculator, one row per figure: " & _
                    "E and C from the OK legs on LegCalc, the other figures from Positions."
                Text = Text & vbLf & "- EXCLUDED: every leg of the transaction is excluded " & _
                    "on LegCalc. WITHHELD: its netting set is not VALID on Results."
                Text = Text & vbLf & "- Written by Run SFT; every operation empties it " & _
                    "first. Filter the header to select rows: ReconSummary follows the filter."
            Case "shReconSummary"
                Text = "Counts by result class, and the sum and the largest of the absolute " & _
                    "differences, of the rows each reconciliation sheet shows: a filter on " & _
                    "Reconciliation or TransactionReconciliation changes them."
                Text = Text & vbLf & vbLf & "Formulas only; nothing to enter."
            Case "shTestCatalogue"
                Text = "Expected values of tests/derivations/sft_reference.py, an " & _
                    "independent implementation of the same specification, against Results after " & _
                    "Run SFT. Result: PASS, FAIL, or NOT RUN while there is no run. Every " & _
                    "expected value is ILLUSTRATIVE: no published worked example exists for these " & _
                    "portfolios."
            Case "shFormulaTest"
                Text = "Unit tests of the SFT_* worksheet functions: each row calls one " & _
                    "function and compares it with a hand-calculated value within the Tolerance " & _
                    "cell. The cells show #NAME? until the VBA modules are imported; press " & _
                    "Ctrl+Alt+F9 afterwards."
            Case "shBaselVsCRR"
                Text = "The differences between Basel CRE22 / CRE20 and the EU CRR, and " & _
                    "how the workbook treats each. Documentation only: a run reads nothing here."
            Case "shReadme"
                Text = "How to use the workbook, the sign and input conventions, the " & _
                    "methodology per netting set, the sheets, the worksheet functions, and the " & _
                    "scope and limitations."
                Text = Text & vbLf & vbLf & "Each section opens and closes with the " & _
                    "button at the left of its heading."
            Case Else
                Text = vbNullString
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The text built, empty for a sheet without help
        SheetHelpText = Text

End Function

'
'------------------------------------------------------------------------------
'
'                                BUTTON FEEDBACK
'
'------------------------------------------------------------------------------
'

Public Sub PressFeedback()

'
'------------------------------------------------------------------------------
'                      SHOW THE PRESS OF THE CLICKED BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   Make a click on a button look like a press: the shape moves 2 pixels down
'   and to the right and changes colour for a moment, then goes back.
'
' WHY THIS EXISTS
'   A shape does not react to a click by itself, so that the user cannot see
'   that the click was taken.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing in silent mode, or when the macro was not started by the
'     click of a shape (Alt+F8, another macro, a test that runs it by name)
'   - Finds the shape that was clicked, presses it, lets Excel draw it for
'     PRESS_HOLD_SECONDS, releases it and lets Excel draw it again for
'     PRESS_REDRAW_SECONDS, so that a message box opened at once by the
'     operation does not appear over a button still drawn pressed
'
' ERROR POLICY
'   Never raises: the feedback must not stop the operation of the button. A
'   failure puts the shape back and the operation goes on.
'
' DEPENDENCIES
'   ClickedShape, PressShape, Hold, ReleaseShape
'
' NOTES
'   Every button macro calls it first. The shape is back in its place and
'   drawn so before the operation starts, so that a long run never leaves a
'   button pressed.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target          As Object   'The shape that was clicked

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'The feedback never stops an operation
        On Error GoTo FeedbackFailed

'------------------------------------------------------------------------------
' PRESS
'------------------------------------------------------------------------------
    'Press, show and release the clicked shape, if there is one
        If Not gSilent Then
            Set Target = ClickedShape()
            If Not Target Is Nothing Then
                PressShape Target
                Hold PRESS_HOLD_SECONDS
                ReleaseShape
                'Draw the released shape before a message box can open over the sheet
                Application.ScreenRefresh
                Hold PRESS_REDRAW_SECONDS
            End If
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the shape and leave
        Set Target = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
FeedbackFailed:
    'Put the shape back and let the operation go on
        On Error Resume Next
        ReleaseShape
        Set Target = Nothing

End Sub

Public Sub PressShape( _
    ByVal Target As Object)

'
'------------------------------------------------------------------------------
'                              PRESS A SHAPE
'------------------------------------------------------------------------------
' PURPOSE
'   Move a shape PRESS_OFFSET_POINTS down and to the right and give it its
'   pressed colour, remembering where it was and what colour it had.
'
' WHY THIS EXISTS
'   The press is split from the click so that a test can look at the shape
'   while it is pressed.
'
' INPUTS
'   Target
'     The shape to press: a button of a sheet, or a member of its group.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Releases the shape pressed before, if one was left pressed
'   - Stores Left, Top and the fill colour of Target
'   - Moves Target and sets the pressed colour of its fill
'
' ERROR POLICY
'   Raises the error of the object model, for instance when the shape cannot
'   be changed. A change made before the error is undone by ReleaseShape.
'
' DEPENDENCIES
'   ReleaseShape, PressedColor; the Shape object model.
'
' NOTES
'   Only one shape is pressed at a time; ReleaseShape puts it back.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRESS
'------------------------------------------------------------------------------
    'A shape pressed before is released first
        ReleaseShape
    'Remember the shape, its place and its colour
        Set mPressedShape = Target
        mPressedLeft = Target.Left
        mPressedTop = Target.Top
        mPressedFill = Target.Fill.ForeColor.RGB
    'Move it down and to the right, and darken or lighten it
        Target.Left = mPressedLeft + PRESS_OFFSET_POINTS
        Target.Top = mPressedTop + PRESS_OFFSET_POINTS
        Target.Fill.ForeColor.RGB = PressedColor(mPressedFill)

End Sub

Public Sub ReleaseShape()

'
'------------------------------------------------------------------------------
'                         PUT A PRESSED SHAPE BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Put the shape pressed by PressShape back in its place with its colour.
'
' WHY THIS EXISTS
'   A shape left pressed would stay 2 pixels off its place and in the wrong
'   colour, so every way out of a press ends here.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores Left, Top and the fill colour stored by PressShape and forgets
'   the shape. Does nothing when no shape is pressed.
'
' ERROR POLICY
'   Raises the error of the object model; the shape is forgotten first, so
'   that a second call never repeats a failed restoration.
'
' DEPENDENCIES
'   The Shape object model.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target          As Object   'The shape that is pressed

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Nothing is pressed
        If mPressedShape Is Nothing Then Exit Sub
    'Forget the shape first, then put it back
        Set Target = mPressedShape
        Set mPressedShape = Nothing
        Target.Left = mPressedLeft
        Target.Top = mPressedTop
        Target.Fill.ForeColor.RGB = mPressedFill

End Sub

Private Function ClickedShape() As Object

'
'------------------------------------------------------------------------------
'                      FIND THE SHAPE THAT WAS CLICKED
'------------------------------------------------------------------------------
' PURPOSE
'   Return the button whose click started the macro, or Nothing.
'
' RETURNS
'   The shape named by Application.Caller on the active sheet, looked for
'   among the shapes of the sheet and then among the members of its groups.
'   Nothing when the macro was not started by a shape, when no such shape
'   exists, or when the name is that of a whole group, which cannot be told
'   from a click on one of its members.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ShapeName       As String   'Name Excel gives as the caller
    Dim Item            As Object   'Each shape of the active sheet
    Dim Found           As Object   'The shape with that name

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'The caller of a macro run from the click of a shape is the name of the shape;
    'anything else (an error value, a range) leaves the name empty
        On Error Resume Next
        ShapeName = VBA.CStr(Application.Caller)
        On Error GoTo 0
        If VBA.LenB(ShapeName) = 0 Then Exit Function
    'A shape of the sheet itself
        On Error Resume Next
        Set Found = ActiveSheet.Shapes(ShapeName)
        On Error GoTo 0
    'A member of a group
        If Found Is Nothing Then
            For Each Item In ActiveSheet.Shapes
                If Item.Type = msoGroup Then
                    On Error Resume Next
                    Set Found = Item.GroupItems(ShapeName)
                    On Error GoTo 0
                    If Not Found Is Nothing Then Exit For
                End If
            Next Item
        End If
    'A whole group is not a button
        If Not Found Is Nothing Then
            If Found.Type <> msoGroup Then Set ClickedShape = Found
        End If

End Function

Private Function PressedColor( _
    ByVal FillColor As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                         GIVE THE COLOUR OF A PRESSED SHAPE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the colour a fill takes while its shape is pressed: lighter for a
'   dark fill, darker for a light one, so that the change shows on both.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Red             As Long     'Red part of the fill
    Dim Green           As Long     'Green part of the fill
    Dim Blue            As Long     'Blue part of the fill

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Split the colour (RGB is stored as blue, green, red)
        Red = FillColor And &HFF&
        Green = (FillColor \ &H100&) And &HFF&
        Blue = (FillColor \ &H10000) And &HFF&
    'A dark fill goes 30% towards white, a light one 18% towards black
        If (Red * 299 + Green * 587 + Blue * 114) \ 1000 < 128 Then
            PressedColor = VBA.RGB(Red + (255 - Red) * 3 \ 10, Green + (255 - Green) * 3 \ 10, _
                Blue + (255 - Blue) * 3 \ 10)
        Else
            PressedColor = VBA.RGB(Red * 82 \ 100, Green * 82 \ 100, Blue * 82 \ 100)
        End If

End Function

Private Sub Hold( _
    ByVal Seconds As Double)
'
'------------------------------------------------------------------------------
'                      LET EXCEL DRAW FOR A FEW MOMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Wait for Seconds while letting Excel redraw the sheet, so that the
'   pressed shape is seen before the operation starts.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim StartTime       As Double   'Timer when the wait started

'------------------------------------------------------------------------------
' WAIT
'------------------------------------------------------------------------------
    'Wait; Timer starts again at midnight, which ends the wait
        StartTime = VBA.Timer
        Do While VBA.Timer >= StartTime And VBA.Timer - StartTime < Seconds
            DoEvents
        Loop

End Sub

'
'------------------------------------------------------------------------------
'
'                               NAVIGATION BAR
'
'------------------------------------------------------------------------------
'

Public Sub ToggleNavigationBar()

'
'------------------------------------------------------------------------------
'                 HIDE THE BAR WHEN SHOWN, SHOW IT WHEN HIDDEN
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: hide the navigation bar when it is shown and show it when
'   it is hidden, on every sheet at once: column A and all the shapes of the
'   bar, with the triangle that does the opposite.
'
' WHY THIS EXISTS
'   The two triangles in B1 of every sheet call this macro by name; the bar
'   is drawn into the template by tools/navigation_bar.py.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the state of the bar from column A of Home, protects
'   the sheets for the user interface only, then hides or shows column A
'   and the bar's shapes on every worksheet with the bar. The Saved flag and
'   screen updating are kept. A message is shown, or raised to the caller
'   while gSilent is True, when an operation is running or a sheet cannot
'   be changed.
'
' ERROR POLICY
'   Reported in a message box, or raised to the caller while gSilent is
'   True; the Saved flag and screen updating are restored first.
'
' DEPENDENCIES
'   ProtectSheets, NavigationBarShown, ApplyNavigationBar, Notify
'
' NOTES
'   The hyperlinks of the bar need no macro, so the bar works with macros
'   disabled; only the triangles need them. tools/navigation_bar.py links
'   the triangles to this name, as [0]!ToggleNavigationBar: renaming it
'   would break them.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ToggleNavigationBar"

    Dim ErrorNumber             As Long         'The error's number
    Dim ErrorDescription        As String       'The error's description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report an error instead of leaving it to Excel
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' REFUSE WHILE AN OPERATION RUNS
'------------------------------------------------------------------------------
    'Leave the bar as it is while a run is in progress
        If mRunning Then
            Notify "An SFT operation is already running.", vbExclamation
            Exit Sub
        End If

'------------------------------------------------------------------------------
' TOGGLE
'------------------------------------------------------------------------------
    'Protect for the user interface only, so that the macro can change the sheets
        ProtectSheets
    'Ask for the state the bar is not in
        ApplyNavigationBar Not NavigationBarShown()

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before any other call resets it
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Report it, or raise it to the caller in silent mode
        If gSilent Then
            Err.Raise ErrorNumber, PROC_NAME, "Navigation bar: " & ErrorDescription
        End If
        Notify "Navigation bar: " & ErrorDescription, vbExclamation

End Sub

Public Function NavigationBarShown() As Boolean

'
'------------------------------------------------------------------------------
'                    TELL WHETHER THE BAR IS SHOWN
'------------------------------------------------------------------------------
' PURPOSE
'   Return True when the navigation bar is shown, that is, when column A of
'   Home is not hidden.
'
' WHY THIS EXISTS
'   The state of the bar is the one the workbook holds: it is saved with the
'   file, and the toggle and the tests read it from here.
'
' INPUTS
'   None
'
' RETURNS
'   True when the bar is shown; False when it is hidden.
'
' BEHAVIOR
'   Reads Columns(1).Hidden of Home. ApplyNavigationBar sets it on every
'   worksheet with the bar at once.
'
' ERROR POLICY
'   None: a workbook without Home raises Excel's own error.
'
' DEPENDENCIES
'   M_Sheets.GetSheet, CORE_Config (SH_HOME)
'
' NOTES
'   Not the first worksheet: the Cover, first since #423, carries no bar.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The bar is shown while column A is visible
        NavigationBarShown = Not GetSheet(SH_HOME).Columns(1).Hidden

End Function

Private Function ApplyNavigationBar( _
    ByVal Shown As Boolean) _
    As Long

'
'------------------------------------------------------------------------------
'                      SHOW OR HIDE THE BAR ON EVERY SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Show or hide column A and the shapes of the navigation bar on every
'   worksheet, and return the number of worksheets changed.
'
' INPUTS
'   Shown
'      True to show the bar, False to hide it.
'
' RETURNS
'   The number of worksheets changed.
'
' BEHAVIOR
'   On each worksheet but the Cover, which carries no bar (#423): column A
'   is hidden unless Shown; the two blocks of the bar and the triangle that
'   hides it follow Shown; the triangle that shows it does the opposite.
'   Keeps the workbook's Saved flag and screen updating.
'
' ERROR POLICY
'   The first error is copied, the Saved flag and screen updating are
'   restored, and the error is raised again.
'
' DEPENDENCIES
'   CORE_Config (SH_COVER)
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ApplyNavigationBar"

    Dim Sheet                   As Worksheet    'Each worksheet
    Dim Item                    As Shape        'Each shape of a sheet
    Dim WasSaved                As Boolean      'The workbook's Saved flag before
    Dim SavedScreen             As Boolean      'Screen updating before
    Dim Changed                 As Long         'Worksheets changed
    Dim ErrorNumber             As Long         'The error's number
    Dim ErrorDescription        As String       'The error's description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Keep the Saved flag and screen updating, and change the sheets at once
        WasSaved = ThisWorkbook.Saved
        SavedScreen = Application.ScreenUpdating
        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Column A, the two blocks and the triangle that hides the bar follow the
    'state; the triangle that shows it does the opposite. The Cover keeps
    'its column A, a margin, and has no bar
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Name <> SH_COVER Then
                Sheet.Columns(1).Hidden = Not Shown
                For Each Item In Sheet.Shapes
                    Select Case Item.Name
                        Case NAV_GROUP_TOP, NAV_GROUP_REST, NAV_TOGGLE_HIDE
                            Item.Visible = IIf(Shown, msoTrue, msoFalse)
                        Case NAV_TOGGLE_SHOW
                            Item.Visible = IIf(Shown, msoFalse, msoTrue)
                        Case Else
                            'Not a shape of the bar
                    End Select
                Next Item
                Changed = Changed + 1
            End If
        Next Sheet

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Restore screen updating and the Saved flag, and return the count
        Application.ScreenUpdating = SavedScreen
        ThisWorkbook.Saved = WasSaved
        ApplyNavigationBar = Changed

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before the cleanup resets it
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Restore screen updating and the Saved flag
        On Error Resume Next
        Application.ScreenUpdating = SavedScreen
        ThisWorkbook.Saved = WasSaved
        On Error GoTo 0
    'Raise the error again
        Err.Raise ErrorNumber, PROC_NAME, "A sheet could not be changed: " & ErrorDescription

End Function

'
'------------------------------------------------------------------------------
'
'                                   FX TABLE
'
'------------------------------------------------------------------------------
'

Public Sub ReportingCurrencyChanged( _
    ByVal Sh As Object, _
    ByVal Target As Range)
'
'------------------------------------------------------------------------------
'             OFFER TO REBASE THE FX TABLE ON A NEW REPORTING CCY
'------------------------------------------------------------------------------
' PURPOSE
'   When the user changes the reporting currency on Params, offer to rebase
'   the FX table on it.
'
' WHY THIS EXISTS
'   The rates are units of each currency per 1 unit of the reporting
'   currency, so after a change of the reporting currency they are still
'   those of the old one, and a run stops because the rate of the new one
'   is not 1. ThisWorkbook.Workbook_SheetChange calls it for every edit.
'
' INPUTS
'   Sh
'     The sheet that changed.
'
'   Target
'     The cells that changed.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Asks nothing when the edit is not the reporting currency of Params,
'     while an operation runs, in silent mode, when the new currency is
'     not three letters, not in the FX table or its rate is not a number
'     above zero, or when its rate is already 1
'   - Otherwise asks, with No as the default, whether to rebase the table:
'     Yes runs RebaseFxTable and reports what it did or why it refused
'
' ERROR POLICY
'   Never raises: an edit must never fail because of it.
'
' DEPENDENCIES
'   FxTableRate, RebaseFxTable, RebaseMessage, Notify; M_Sheets.NamedCell;
'   CORE_Util.SafeStr.
'
' NOTES
'   Undo cannot bring the rates back after a rebase, as for any change a
'   macro makes; the question says so.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ReportingCurrencyChanged"

    Dim Cell                    As Range        'ReportingCcy
    Dim Code                    As String       'The new reporting currency
    Dim Rate                    As Double       'Its rate in the FX table
    Dim Problem                 As String       'Why nothing was rebased
    Dim ResultLine              As String       'What the rebase returned
    Dim Question                As String       'The question asked

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never let an edit fail because of the question
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' DECIDE WHETHER TO ASK
'------------------------------------------------------------------------------
    'Ask nothing while an operation runs or in silent mode
        If mRunning Or gSilent Then Exit Sub
    'Ask only for an edit of the reporting currency on its own sheet
        Set Cell = M_Sheets.NamedCell(PRM_REPCCY)
        If Cell Is Nothing Then Exit Sub
        If Not Sh Is Cell.Worksheet Then Exit Sub
        If Application.Intersect(Target, Cell) Is Nothing Then Exit Sub
    'Ask only for a three-letter code with a rate other than 1
        Code = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Cell.Cells(1, 1).Value2)))
        If Not Code Like "[A-Z][A-Z][A-Z]" Then Exit Sub
        Rate = FxTableRate(Code)
        If Rate <= 0# Or Abs(Rate - 1#) <= 0.000000000001 Then Exit Sub

'------------------------------------------------------------------------------
' ASK AND REBASE
'------------------------------------------------------------------------------
    'Name the currency and its rate, with No as the default
        Question = "The reporting currency is now " & Code & ", whose rate in the FX table is " & _
            VBA.CStr(Rate) & "." & vbLf & vbLf & "Rebase the FX table on " & Code & _
            "? Every rate is divided by " & VBA.CStr(Rate) & ", so that " & Code & _
            " is 1 and every other rate is in units per 1 " & Code & _
            ". Undo cannot bring the rates back." & vbLf & vbLf & _
            "Without it the next run stops, until the rates are rebased."
        If MsgBox(Question, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbYes Then Exit Sub
    'Rebase and say what was done, or why not
        ResultLine = RebaseFxTable(Code, Problem)
        If VBA.Len(Problem) > 0 Then
            Notify "The FX table was not rebased." & vbLf & vbLf & Problem, vbExclamation
        Else
            Notify RebaseMessage(ResultLine, Code), vbInformation
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the cell, then exit before the error handler
        Set Cell = Nothing
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the error once, never to the edit
        Debug.Print PROC_NAME & ": error " & Err.Number & " - " & Err.Description
        Set Cell = Nothing

End Sub

Public Function RebaseFxTable_Silent( _
    Optional ByVal Code As String = vbNullString) As String
'
'------------------------------------------------------------------------------
'                     REBASE THE FX TABLE WITHOUT A DIALOG
'------------------------------------------------------------------------------
' PURPOSE
'   Rebase the FX table on Code, or on the reporting currency of Params
'   when Code is blank, without a question or a message, for automation
'   and tests.
'
' WHY THIS EXISTS
'   The question of ReportingCurrencyChanged is not asked in silent mode,
'   so automation needs its own entry, as RunSFT_Silent for a run.
'
' INPUTS
'   Code
'     The currency the table is rebased on; blank for ReportingCcy.
'
' RETURNS
'   "RESULT=REBASED; currency=XXX; divisor=D; rates=N[; not_rebased=A,B]",
'   "RESULT=UNCHANGED; currency=XXX" when its rate is already 1, or
'   "RESULT=REFUSED; reason=..." with the reason.
'
' BEHAVIOR
'   See RebaseFxTable.
'
' ERROR POLICY
'   Raises ERR_RUN_ACTIVE while an operation runs; an error of the rebase
'   puts the rates back and is raised again.
'
' DEPENDENCIES
'   RebaseFxTable; M_Sheets.NamedCell; CORE_Util.SafeStr.
'
' NOTES
'   Call example:
'       Debug.Print Application.Run("M_Main.RebaseFxTable_Silent", "USD")
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.RebaseFxTable_Silent"

    Dim Problem                 As String       'Why nothing was rebased

'------------------------------------------------------------------------------
' VALIDATE STATE
'------------------------------------------------------------------------------
    'Refuse while an operation runs
        If mRunning Then
            Err.Raise ERR_RUN_ACTIVE, PROC_NAME, "An SFT operation is already running."
        End If

'------------------------------------------------------------------------------
' REBASE
'------------------------------------------------------------------------------
    'Take the reporting currency when no code is given
        If VBA.Len(VBA.Trim$(Code)) = 0 Then
            If Not M_Sheets.NamedCell(PRM_REPCCY) Is Nothing Then
                Code = CORE_Util.SafeStr(M_Sheets.NamedCell(PRM_REPCCY).Value2)
            End If
        End If
    'Rebase and return the result line
        RebaseFxTable_Silent = RebaseFxTable(VBA.UCase$(VBA.Trim$(Code)), Problem)

End Function

Private Function RebaseFxTable( _
    ByVal Code As String, _
    ByRef Problem As String) As String
'
'------------------------------------------------------------------------------
'                   EXPRESS THE FX TABLE PER 1 UNIT OF CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Divide every rate of the FX table by the rate of Code, which becomes
'   exactly 1, so that every rate is in units per 1 unit of Code.
'
' WHY THIS EXISTS
'   The rates are relative: dividing them all by one of them changes no
'   conversion, and makes the table fit a new reporting currency.
'
' INPUTS
'   Code
'     The currency the table is rebased on, a three-letter code.
'
'   Problem
'     Set to the reason when the rebase is refused; empty otherwise.
'
' RETURNS
'   The result line of RebaseFxTable_Silent.
'
' BEHAVIOR
'   - Refuses a code that is not three letters, or not in the table with a
'     rate above zero; returns UNCHANGED when its rate is already 1
'   - Works out every new rate first: a rate that is a formula, or not a
'     number above zero, stays as it is and is listed in not_rebased; the
'     rebase is refused when the rate of Code itself is a formula, which
'     it would replace by 1, or when a currency cell holds a worksheet
'     error: the rows are read past it, as the run reads them, so no rate
'     below it is left on the old reporting currency unlisted
'   - Then writes them all, with events off, or none
'   - A table as Download prices wrote it keeps that status: its
'     fingerprint in FX_PriceFingerprint is written again after the rebase
'
' ERROR POLICY
'   A refusal is returned, not raised. An error puts every rate and the
'   fingerprint back and is raised again.
'
' DEPENDENCIES
'   FxTableRate, ProtectSheets, PutFxPrint; M_Engine.FxTableFingerprint;
'   M_Sheets.NamedCell; CORE_Util for IsBlankCell and SafeStr.
'
' NOTES
'   The divisor is written with Str$, with a decimal point whatever the
'   locale.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.RebaseFxTable"

    Dim Header                  As Range        'Header cell of the FX table
    Dim Rows                    As Long         'Currencies listed below it
    Dim RowIndex                As Long         'Row below the header
    Dim RowCode                 As String       'Currency of the row
    Dim RateCell                As Range        'Rate of the row
    Dim Divisor                 As Double       'The rate of Code
    Dim Kept()                  As Variant      'Each rate before, as entered
    Dim NewRates()              As Variant      'Each rate after; Empty when it stays
    Dim Rebased                 As Long         'Rates divided
    Dim Skipped                 As String       'Currencies whose rate stays
    Dim EventsOn                As Boolean      'Events were enabled
    Dim Started                 As Boolean      'The writing began
    Dim AsDownloaded            As Boolean      'The table is as Download prices wrote it
    Dim KeptPrint               As Variant      'FX_PriceFingerprint before
    Dim ErrorNumber             As Long         'The error to raise again
    Dim ErrorDescription        As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Put the rates back and raise again on any error
        On Error GoTo ErrorHandler
        Problem = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse a code that is not three letters
        If Not Code Like "[A-Z][A-Z][A-Z]" Then
            Problem = "the currency '" & Code & "' is not a three-letter code."
            RebaseFxTable = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
    'Refuse a currency without a usable rate; leave a table already on it
        Divisor = FxTableRate(Code)
        If Divisor = 0# Then
            Problem = Code & " is not in the FX table, or its rate is not a number above zero."
            RebaseFxTable = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
        If Abs(Divisor - 1#) <= 0.000000000001 Then
            RebaseFxTable = "RESULT=UNCHANGED; currency=" & Code
            Exit Function
        End If

'------------------------------------------------------------------------------
' WORK OUT THE NEW RATES
'------------------------------------------------------------------------------
    'Count the currencies down to the first blank one, past an error as the run does
        Set Header = M_Sheets.NamedCell(NM_FX_TABLE)
        Do While Not CORE_Util.IsBlankCell(Header.Offset(Rows + 1, 0).Value) Or _
            VBA.IsError(Header.Offset(Rows + 1, 0).Value)
            Rows = Rows + 1
        Loop
        ReDim Kept(1 To Rows)
        ReDim NewRates(1 To Rows)
    'Divide each usable rate; keep and list the others
        For RowIndex = 1 To Rows
            Set RateCell = Header.Offset(RowIndex, 2)
            RowCode = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(RowIndex, 0).Value2)))
            Kept(RowIndex) = RateCell.Formula
            If VBA.IsError(Header.Offset(RowIndex, 0).Value) Then
                Problem = "the currency in row " & (Header.Row + RowIndex) & " of Params is a worksheet " & _
                    "error, so its rate could not be rebased: correct it first."
                RebaseFxTable = "RESULT=REFUSED; reason=" & Problem
                GoTo CleanExit
            ElseIf RowCode = Code Then
                If RateCell.HasFormula Then
                    Problem = "the rate of " & Code & " is a formula, which a rebase would replace by 1: " & _
                        "write its rate as a number first."
                    RebaseFxTable = "RESULT=REFUSED; reason=" & Problem
                    GoTo CleanExit
                End If
                NewRates(RowIndex) = 1#
            ElseIf RateCell.HasFormula Or VBA.VarType(RateCell.Value2) <> vbDouble Then
                Skipped = Skipped & VBA.IIf(VBA.Len(Skipped) > 0, ",", vbNullString) & RowCode
            ElseIf RateCell.Value2 <= 0# Then
                Skipped = Skipped & VBA.IIf(VBA.Len(Skipped) > 0, ",", vbNullString) & RowCode
            Else
                NewRates(RowIndex) = RateCell.Value2 / Divisor
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' WRITE THEM ALL, OR NONE
'------------------------------------------------------------------------------
    'A table as downloaded stays so: its fingerprint follows the rebase
        If Not M_Sheets.NamedCell(NM_FX_PRICE_FP) Is Nothing Then
            KeptPrint = M_Sheets.NamedCell(NM_FX_PRICE_FP).Value2
            AsDownloaded = VBA.Len(CORE_Util.SafeStr(KeptPrint)) > 0 And _
                CORE_Util.SafeStr(KeptPrint) = M_Engine.FxTableFingerprint()
        End If
    'Write with events off, protected for the user interface only
        mRunning = True
        EventsOn = Application.EnableEvents
        Application.EnableEvents = False
        ProtectSheets
        Started = True
        For RowIndex = 1 To Rows
            If Not VBA.IsEmpty(NewRates(RowIndex)) Then
                Header.Offset(RowIndex, 2).Value2 = NewRates(RowIndex)
                Rebased = Rebased + 1
            End If
        Next RowIndex
        If AsDownloaded Then PutFxPrint M_Engine.FxTableFingerprint()
        Application.EnableEvents = EventsOn
        mRunning = False
    'Return what was done
        RebaseFxTable = "RESULT=REBASED; currency=" & Code & "; divisor=" & VBA.Trim$(VBA.Str$(Divisor)) & _
            "; rates=" & Rebased & VBA.IIf(VBA.Len(Skipped) > 0, "; not_rebased=" & Skipped, vbNullString)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanExit:
    'Release the ranges, then exit before the error handler
        Set RateCell = Nothing
        Set Header = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before any other call resets it
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Put every rate back, then the events and the re-entry flag
        On Error Resume Next
        If Started Then
            For RowIndex = 1 To Rows
                Header.Offset(RowIndex, 2).Formula = Kept(RowIndex)
            Next RowIndex
            If AsDownloaded Then PutFxPrint KeptPrint
            Application.EnableEvents = EventsOn
        End If
        mRunning = False
        Set RateCell = Nothing
        Set Header = Nothing
        On Error GoTo 0
    'Raise the error again
        Err.Raise ErrorNumber, PROC_NAME, "FX table not rebased: " & ErrorDescription

End Function

Private Function FxTableRate(ByVal Code As String) As Double

'
'------------------------------------------------------------------------------
'                         GIVE THE RATE OF A CURRENCY
'------------------------------------------------------------------------------
' PURPOSE
'   The rate of Code in the FX table: 0 when the table has no such
'   currency, or its rate is not a number above zero.
'
' WHY THIS EXISTS
'   The question and the rebase both need the rate of the new reporting
'   currency as the table holds it, before any run has read the table.
'
' INPUTS
'   Code
'     A three-letter currency code, in upper case.
'
' RETURNS
'   The rate of its first row, or 0.
'
' BEHAVIOR
'   Reads the rows below the header down to the first blank currency, past
'   a currency cell that holds a worksheet error, as the run does; the
'   value of a formula counts, as Excel shows it.
'
' ERROR POLICY
'   Excel's errors are raised to the caller.
'
' DEPENDENCIES
'   M_Sheets.NamedCell; CORE_Util for IsBlankCell and SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.FxTableRate"

    Dim Header                  As Range        'Header cell of the FX table
    Dim RowIndex                As Long         'Row below the header
    Dim Found                   As Variant      'The rate of the row

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'The first row of Code, down to the first blank currency, past an error
        Set Header = M_Sheets.NamedCell(NM_FX_TABLE)
        If Header Is Nothing Then Exit Function
        RowIndex = 1
        Do While Not CORE_Util.IsBlankCell(Header.Offset(RowIndex, 0).Value) Or _
            VBA.IsError(Header.Offset(RowIndex, 0).Value)
            If VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(RowIndex, 0).Value2))) = Code Then
                Found = Header.Offset(RowIndex, 2).Value2
                If VBA.VarType(Found) = vbDouble Then
                    If Found > 0# Then FxTableRate = Found
                End If
                Exit Do
            End If
            RowIndex = RowIndex + 1
        Loop
        Set Header = Nothing

End Function

Private Function RebaseMessage( _
    ByVal ResultLine As String, _
    ByVal Code As String) As String
'
'------------------------------------------------------------------------------
'                            DESCRIBE A DONE REBASE
'------------------------------------------------------------------------------
' PURPOSE
'   The message after a rebase of the FX table, with the rates that stayed
'   as they were.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const NOT_REBASED           As String = "; not_rebased="    'Key of the rates left as they were

    Dim At                      As Long         'Where not_rebased starts

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Say what the table is now in
        RebaseMessage = "The FX table is now in units per 1 " & Code & "; " & Code & " is 1."
    'List the rates that stayed
        At = VBA.InStr(1, ResultLine, NOT_REBASED, vbBinaryCompare)
        If At > 0 Then
            RebaseMessage = RebaseMessage & vbLf & vbLf & "Not rebased, as their rate is a formula or not a " & _
                "number above zero: " & VBA.Replace(VBA.Mid$(ResultLine, At + VBA.Len(NOT_REBASED)), ",", ", ") & _
                ". Check them before the next run."
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                                  FX PRICES
'
'------------------------------------------------------------------------------
'

Public Sub DownloadClosingPrices()

'
'------------------------------------------------------------------------------
'                      DOWNLOAD THE RATES OF THE FX TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Button macro: look up the rate of each currency of the FX table on the
'   reporting date from the source chosen in FX_Source and write it as a
'   value in the rate cell of the currency, after a confirmation with Cancel
'   as the default.
'
' WHY THIS EXISTS
'   The rates are typed by hand otherwise. The sources are the closing
'   price of the pair with STOCKHISTORY and the euro reference rate of the
'   ECB, crossed through the euro; the pair is built from the reporting
'   currency and the code of the row. No formula, no data request and no
'   connection is left in the workbook.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Shows the press of the button, then refuses while an operation runs,
'     in silent mode, without a currency with a pair or with an unknown
'     source
'   - Asks, with Cancel as the default, whether to replace the rates
'   - ECB reference rate: LookUpEcbRates asks the ECB data portal over
'     HTTPS and writes the rates in the same call; the message follows
'   - Closing price: StartPriceLookup writes the formulas into the hidden
'     scratch column and the macro returns, as Excel hands the requests of
'     STOCKHISTORY back only when no macro runs; PollClosingPrices, run
'     each second, writes the rates when the prices have come
'
' ERROR POLICY
'   Reports an error in a message and never raises. STOCKHISTORY needs
'   Microsoft 365 and a connection, the ECB a connection to its data
'   portal: without them no rate is changed. In silent mode, where no
'   confirmation can be given, nothing is looked up.
'
' DEPENDENCIES
'   PressFeedback, ClosingPricePairs, PriceSource, PriceQuestion,
'   LookUpEcbRates, StartPriceLookup, SchedulePricePoll, ReportPrices,
'   ClosingPriceDate, Notify.
'
' NOTES
'   Automation calls DownloadClosingPrices_Silent. The status bar shows the
'   wait.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.DownloadClosingPrices"

    Dim Pairs                   As Long         'Currencies with a pair
    Dim Problem                 As String       'Why nothing was looked up
    Dim Source                  As String       'FX_SOURCE_CLOSING or FX_SOURCE_ECB
    Dim Priced                  As Long         'Rates an ECB lookup wrote
    Dim Without                 As String       'Currencies the ECB gave no rate for
    Dim Fixing                  As String       'The day of the ECB rates, when not the reporting date
    Dim ErrorDescription        As String       'The description of an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any error in a message
        On Error GoTo ErrorHandler
    'Show the press of the button
        PressFeedback

'------------------------------------------------------------------------------
' CONFIRM
'------------------------------------------------------------------------------
    'Refuse while an operation runs, and in silent mode
        If mRunning Then
            Notify "An SFT operation is already running.", vbExclamation
            Exit Sub
        End If
        If gSilent Then
            Notify "Nothing was looked up." & vbLf & vbLf & "A lookup is confirmed in a dialog, which silent mode " & _
                "does not show. Automation calls DownloadClosingPrices_Silent.", vbExclamation
            Exit Sub
        End If
    'Refuse without a pair or with an unknown source
        Pairs = ClosingPricePairs()
        If Pairs = 0 Then
            Notify "No currency of the FX table has a pair: nothing to look up.", vbExclamation
            Exit Sub
        End If
        Source = PriceSource(vbNullString, Problem)
        If VBA.Len(Problem) > 0 Then
            Notify "Nothing was looked up." & vbLf & vbLf & Problem, vbExclamation
            Exit Sub
        End If
    'Ask, with Cancel as the default
        If MsgBox(PriceQuestion(Pairs, Source), vbOKCancel + vbQuestion + vbDefaultButton2, MSG_TITLE) <> vbOK Then
            Exit Sub
        End If

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
    'The ECB: one request, answered within this call
        If Source = FX_SOURCE_ECB Then
            Application.Cursor = xlWait
            Application.StatusBar = "Downloading the ECB reference rates of " & ClosingPriceDate() & "..."
            LookUpEcbRates Priced, Without, Problem, Fixing
            Application.Cursor = xlDefault
            Application.StatusBar = False
            ReportPrices Priced, Without, Problem, Source, Fixing
            Exit Sub
        End If
    'STOCKHISTORY: the formulas now, the prices from the timer
        If Not StartPriceLookup(Problem) Then
            ReportPrices 0, vbNullString, Problem, Source
            Exit Sub
        End If
        Application.StatusBar = "Downloading the prices of " & ClosingPriceDate() & "..."
        SchedulePricePoll

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave the timer to read the prices
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before any other call resets it
        ErrorDescription = Err.Description
    'Put the cursor and the status bar back, then report the error
        On Error Resume Next
        Application.Cursor = xlDefault
        Application.StatusBar = False
        On Error GoTo 0
        Notify "Download prices: " & ErrorDescription, vbCritical

End Sub

Public Sub PollClosingPrices()

'
'------------------------------------------------------------------------------
'                    READ THE CLOSING PRICES WHEN THEY COME
'------------------------------------------------------------------------------
' PURPOSE
'   Look at the scratch cells of the lookup DownloadClosingPrices started:
'   while a price is still awaited and the wait is not over, run again in
'   a second; otherwise write the rates and report them.
'
' WHY THIS EXISTS
'   Excel hands the requests of STOCKHISTORY back only when no macro runs,
'   so the prices are read by a timer, not by the button macro.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when no lookup is running
'   - While a scratch cell shows a request in progress and the deadline is
'     not reached, shows the seconds waited and runs again in a second
'   - Otherwise FinishPriceLookup writes the rates, or puts everything
'     back, and ReportPrices shows the outcome
'
' ERROR POLICY
'   An error puts every rate back (AbandonPriceLookup) and is shown in a
'   message; never raises, as Excel runs it from a timer.
'
' DEPENDENCIES
'   PricesPending, SchedulePricePoll, FinishPriceLookup,
'   AbandonPriceLookup, ReportPrices, ClosingPriceDate, Notify.
'
' NOTES
'   Application.OnTime runs it by name, so it must stay public.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PollClosingPrices"

    Dim Priced                  As Long         'Rates written
    Dim Without                 As String       'Currencies with no price
    Dim Problem                 As String       'Why no rate was changed
    Dim ErrorDescription        As String       'The description of an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'The poll that ran is no longer scheduled
        mPollAt = 0
        If Not mPriceActive Then Exit Sub
    'Put everything back on any error
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' WAIT OR FINISH
'------------------------------------------------------------------------------
    'Wait while a price is awaited and the deadline is not reached
        If PricesPending() And VBA.Now < mPriceDeadline Then
            Application.StatusBar = "Downloading the prices of " & ClosingPriceDate() & "... " & _
                VBA.Format$((VBA.Now - mPriceStarted) * 86400#, "0") & " s"
            SchedulePricePoll
            Exit Sub
        End If
    'Write the rates, or put everything back, and report
        FinishPriceLookup Priced, Without, Problem
        ReportPrices Priced, Without, Problem, FX_SOURCE_CLOSING

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'The lookup is over
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, put everything back and report it
        ErrorDescription = Err.Description
        AbandonPriceLookup
        Notify "Download closing prices: " & ErrorDescription, vbCritical

End Sub

Public Sub CancelPriceLookup()

'
'------------------------------------------------------------------------------
'                       STOP A LOOKUP OF CLOSING PRICES
'------------------------------------------------------------------------------
' PURPOSE
'   Stop a lookup of closing prices that is still running, putting back
'   every rate it wrote and the calculation mode, and empty the scratch
'   column.
'
' WHY THIS EXISTS
'   A workbook saved or closed while the prices are awaited must not keep
'   the price formulas, nor leave a timer that runs in a closed workbook.
'   ThisWorkbook.Workbook_BeforeSave and Workbook_BeforeClose call it.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when no lookup is running; otherwise runs
'   AbandonPriceLookup with events off, then turns them back on as they
'   were.
'
' ERROR POLICY
'   Never raises: a save or a close must never fail because of it.
'
' DEPENDENCIES
'   AbandonPriceLookup.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.CancelPriceLookup"

    Dim EventsOn                As Boolean      'Events were enabled

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'Abandon a running lookup with events off
        If mPriceActive Then
            On Error Resume Next
            EventsOn = Application.EnableEvents
            Application.EnableEvents = False
            AbandonPriceLookup
            Application.EnableEvents = EventsOn
            On Error GoTo 0
        End If

End Sub

Public Function DownloadClosingPrices_Silent( _
    Optional ByVal Source As String = vbNullString) As String
'
'------------------------------------------------------------------------------
'                     DOWNLOAD THE RATES WITHOUT A DIALOG
'------------------------------------------------------------------------------
' PURPOSE
'   Download prices for automation and tests: look up the rates from Source,
'   or from FX_Source when Source is blank, wait for them and return a
'   result line, without a question or a message.
'
' WHY THIS EXISTS
'   The button asks for a confirmation and shows the outcome in a message;
'   a script and the tests need the outcome as text.
'
' INPUTS
'   Source
'     Closing price or ECB reference rate, in any case; blank for the
'     source chosen in FX_Source.
'
' RETURNS
'   "RESULT=PRICED; rates=N; without_price=M[; codes=A,B][; source=ECB]
'   [; fixing=yyyy-mm-dd]", or "RESULT=REFUSED; reason=..." when no rate
'   was changed, for example without STOCKHISTORY or without a connection.
'
' BEHAVIOR
'   - Refuses an unknown source
'   - ECB reference rate: LookUpEcbRates
'   - Closing price: LookUpClosingPrices, which waits with DoEvents for
'     PRICE_WAIT_SECONDS at most
'
' ERROR POLICY
'   Raises ERR_RUN_ACTIVE while an operation runs, and any other error
'   after every rate is put back.
'
' DEPENDENCIES
'   PriceSource, LookUpEcbRates, LookUpClosingPrices.
'
' NOTES
'   The test seams gTestFault and gTestEcbAnswer stand in for the ECB and
'   for STOCKHISTORY in the tests.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.DownloadClosingPrices_Silent"

    Dim Priced                  As Long         'Rates written
    Dim Without                 As String       'Currencies with no price
    Dim Problem                 As String       'Why no rate was changed
    Dim Fixing                  As String       'The day of the ECB rates, when not the reporting date
    Dim Chosen                  As String       'The source used

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse a second operation
        If mRunning Then
            Err.Raise ERR_RUN_ACTIVE, PROC_NAME, _
                "An SFT operation is already running."
        End If

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
    'Look up the rates from the source chosen
        Chosen = PriceSource(Source, Problem)
        If VBA.Len(Problem) > 0 Then
            DownloadClosingPrices_Silent = "RESULT=REFUSED; reason=" & Problem
        ElseIf Chosen = FX_SOURCE_ECB Then
            DownloadClosingPrices_Silent = LookUpEcbRates(Priced, Without, Problem, Fixing)
        Else
            DownloadClosingPrices_Silent = LookUpClosingPrices(Priced, Without, Problem)
        End If

End Function

Private Sub ReportPrices( _
    ByVal Priced As Long, _
    ByVal Without As String, _
    ByVal Problem As String, _
    ByVal Source As String, _
    Optional ByVal Fixing As String = vbNullString)
'
'------------------------------------------------------------------------------
'                         SAY WHAT DOWNLOAD PRICES DID
'------------------------------------------------------------------------------
' PURPOSE
'   Show how many rates were set and from which source, the currencies left
'   as they were, or why no rate was changed.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim What                    As String       'The kind of rate, as the message names it

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'No rate changed: say why
        If VBA.Len(Problem) > 0 Then
            Notify "No rate was changed." & vbLf & vbLf & Problem, vbExclamation
            Exit Sub
        End If
    'Name the rates set, the day of the fixing and the currencies without a rate
        What = VBA.IIf(Source = FX_SOURCE_ECB, "ECB reference rate", "closing price")
        Notify Priced & " rate" & VBA.IIf(Priced = 1, vbNullString, "s") & " set to the " & What & " of " & _
            ClosingPriceDate() & _
            VBA.IIf(VBA.Len(Fixing) > 0, " (the fixing of " & Fixing & ", the last one on or before that day)", _
            vbNullString) & _
            VBA.IIf(VBA.Len(Without) > 0, "; no " & What & " for " & VBA.Replace(Without, ",", ", ") & _
            ", whose rate stays as it was.", "."), _
            VBA.IIf(VBA.Len(Without) > 0, vbExclamation, vbInformation)

End Sub

Private Function PriceQuestion( _
    ByVal Pairs As Long, _
    ByVal Source As String) As String
'
'------------------------------------------------------------------------------
'                       ASK WHETHER TO REPLACE THE RATES
'------------------------------------------------------------------------------
' PURPOSE
'   The question of Download prices: how many rates are replaced, from
'   which source and of which day, what it needs and that Undo cannot
'   bring the rates back.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Currencies              As String       'How many currencies, in words

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the currencies, the source and what it needs
        Currencies = Pairs & " currenc" & VBA.IIf(Pairs = 1, "y", "ies")
        If Source = FX_SOURCE_ECB Then
            PriceQuestion = "Replace the rates of " & Currencies & " with the ECB reference rates of " & _
                ClosingPriceDate() & "?" & vbLf & vbLf & _
                "The rates now in the table are overwritten and Undo cannot bring them back. The rates are " & _
                "asked of the ECB data portal over HTTPS, with the currency codes and the dates only; it needs " & _
                "a connection and takes up to " & PRICE_WAIT_SECONDS & " seconds."
        Else
            PriceQuestion = "Replace the rates of " & Currencies & " with the closing prices of " & _
                ClosingPriceDate() & "?" & vbLf & vbLf & _
                "The rates now in the table are overwritten and Undo cannot bring them back. It needs " & _
                "Microsoft 365 and a connection, and takes up to " & PRICE_WAIT_SECONDS & " seconds."
        End If

End Function

Private Function PriceSource( _
    ByVal Given As String, _
    ByRef Problem As String) As String
'
'------------------------------------------------------------------------------
'                         READ THE SOURCE OF THE RATES
'------------------------------------------------------------------------------
' PURPOSE
'   Return the source of the rates Download prices writes, from Given or
'   from FX_Source.
'
' WHY THIS EXISTS
'   The button reads FX_Source; automation passes a source of its own.
'
' INPUTS
'   Given
'     The source asked for; blank for that of FX_Source.
'
'   Problem
'     Set to why there is no source; "" otherwise.
'
' RETURNS
'   FX_SOURCE_CLOSING or FX_SOURCE_ECB; "" with Problem set when the source
'   is unknown or FX_Source is missing.
'
' BEHAVIOR
'   Case and surrounding spaces are ignored; a blank source is
'   FX_SOURCE_CLOSING, the default of the source cell on Params.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   M_Sheets.NamedCell; CORE_Util.SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PriceSource"

    Dim Cell                    As Range        'FX_Source
    Dim Text                    As String       'The source as given

'------------------------------------------------------------------------------
' READ THE SOURCE
'------------------------------------------------------------------------------
    'Take the source given, else that of FX_Source
        Problem = vbNullString
        Text = VBA.Trim$(Given)
        If VBA.Len(Text) = 0 Then
            Set Cell = M_Sheets.NamedCell(NM_FX_SOURCE)
            If Cell Is Nothing Then
                Problem = "the workbook name '" & NM_FX_SOURCE & "' is missing."
                Exit Function
            End If
            Text = VBA.Trim$(CORE_Util.SafeStr(Cell.Value2))
            Set Cell = Nothing
        End If
    'Map it to one of the two sources
        Select Case VBA.LCase$(Text)
            Case vbNullString, VBA.LCase$(FX_SOURCE_CLOSING)
                PriceSource = FX_SOURCE_CLOSING
            Case VBA.LCase$(FX_SOURCE_ECB)
                PriceSource = FX_SOURCE_ECB
            Case Else
                Problem = "the source of the rates is '" & Text & "': choose " & FX_SOURCE_CLOSING & " or " & _
                    FX_SOURCE_ECB & " beside Download prices on " & SH_PARAMS & "."
        End Select

End Function

Private Function ClosingPair( _
    ByVal Header As Range, _
    ByVal RowIndex As Long) As String
'
'------------------------------------------------------------------------------
'                           BUILD THE PAIR OF A ROW
'------------------------------------------------------------------------------
' PURPOSE
'   The pair of the row RowIndex below the header of the FX table, the
'   reporting currency then the code of the row (EUR/USD); "" for a blank
'   code or the reporting currency itself.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Code                    As String       'The currency of the row
    Dim Reporting               As String       'The reporting currency

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Build the pair from the reporting currency and the code
        Code = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(RowIndex, 0).Value2)))
        Reporting = ReportingCode()
        If VBA.Len(Code) = 0 Or VBA.Len(Reporting) = 0 Or Code = Reporting Then Exit Function
        ClosingPair = Reporting & "/" & Code

End Function

Private Function IsReportingRow( _
    ByVal Header As Range, _
    ByVal RowIndex As Long) As Boolean
'
'------------------------------------------------------------------------------
'                    TELL THE ROW OF THE REPORTING CURRENCY
'------------------------------------------------------------------------------
' PURPOSE
'   True when the code of the row RowIndex below the header of the FX table
'   is the reporting currency.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Code                    As String       'The currency of the row

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Compare the code with the reporting currency
        Code = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(RowIndex, 0).Value2)))
        IsReportingRow = (VBA.Len(Code) > 0 And Code = ReportingCode())

End Function

Private Function ReportingCode() As String

'
'------------------------------------------------------------------------------
'                         READ THE REPORTING CURRENCY
'------------------------------------------------------------------------------
' PURPOSE
'   The reporting currency of Params, trimmed and in capitals; "" when the
'   name is missing.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Cell                    As Range        'ReportingCcy

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the cell when the name is there
        Set Cell = M_Sheets.NamedCell(PRM_REPCCY)
        If Cell Is Nothing Then Exit Function
        ReportingCode = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Cell.Value2)))
        Set Cell = Nothing

End Function

Private Function ClosingPriceDate() As String

'
'------------------------------------------------------------------------------
'                           STATE THE REPORTING DATE
'------------------------------------------------------------------------------
' PURPOSE
'   The reporting date as yyyy-mm-dd for the messages; "the reporting date"
'   when it is not a date.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Format the date, or name it when it is not one
        On Error GoTo NoDate
        ClosingPriceDate = VBA.Format$(VBA.CDate(M_Sheets.NamedCell(PRM_ASOF).Value2), "yyyy-mm-dd")
        Exit Function
NoDate:
        ClosingPriceDate = "the reporting date"

End Function

Private Function FxTableRows(ByVal Header As Range) As Long

'
'------------------------------------------------------------------------------
'                     COUNT THE CURRENCIES OF THE FX TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   The currencies listed below the header of the FX table, down to the
'   first blank code and past a code that is a worksheet error, as the
'   engine reads them.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count down to the first blank code, past an error as the run does
        Do While Not CORE_Util.IsBlankCell(Header.Offset(FxTableRows + 1, 0).Value) Or _
            VBA.IsError(Header.Offset(FxTableRows + 1, 0).Value)
            FxTableRows = FxTableRows + 1
        Loop

End Function

Private Function ClosingPricePairs() As Long

'
'------------------------------------------------------------------------------
'                       COUNT THE CURRENCIES WITH A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   The currencies of the FX table other than the reporting currency; 0
'   when the name of the table is missing.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header                  As Range        'Header cell of the FX table
    Dim RowIndex                As Long         'Row below it

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the rows whose pair is not blank
        Set Header = M_Sheets.NamedCell(NM_FX_TABLE)
        If Header Is Nothing Then Exit Function
        For RowIndex = 1 To FxTableRows(Header)
            If VBA.Len(ClosingPair(Header, RowIndex)) > 0 Then
                ClosingPricePairs = ClosingPricePairs + 1
            End If
        Next RowIndex
        Set Header = Nothing

End Function

Private Sub PutFxPrint(ByVal Fingerprint As Variant)

'
'------------------------------------------------------------------------------
'                     KEEP THE FINGERPRINT OF THE FX TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Write Fingerprint into FX_PriceFingerprint as text, with an apostrophe,
'   so that Excel never reads a fingerprint of digits as a number; a blank
'   one empties the cell.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Empty the cell, or write the fingerprint as text
        If VBA.Len(CORE_Util.SafeStr(Fingerprint)) = 0 Then
            M_Sheets.NamedCell(NM_FX_PRICE_FP).Value2 = vbNullString
        Else
            M_Sheets.NamedCell(NM_FX_PRICE_FP).Value2 = "'" & CORE_Util.SafeStr(Fingerprint)
        End If

End Sub

Private Function LookUpClosingPrices( _
    ByRef Priced As Long, _
    ByRef Without As String, _
    ByRef Problem As String) As String
'
'------------------------------------------------------------------------------
'                     LOOK UP THE CLOSING PRICES AND WAIT
'------------------------------------------------------------------------------
' PURPOSE
'   The closing-price lookup of DownloadClosingPrices_Silent: start it, wait
'   for the prices with DoEvents for PRICE_WAIT_SECONDS at most, and finish
'   it.
'
' WHY THIS EXISTS
'   A script has no timer to wait for: DoEvents lets Excel hand the
'   requests of STOCKHISTORY back while the macro waits.
'
' INPUTS
'   Priced
'     Set to the rates written.
'
'   Without
'     Set to the currencies with no price, separated by commas.
'
'   Problem
'     Set to why no rate was changed; "" otherwise.
'
' RETURNS
'   The result line of FinishPriceLookup, or "RESULT=REFUSED; reason=..."
'   when the lookup could not start.
'
' BEHAVIOR
'   StartPriceLookup, a DoEvents loop while PricesPending, then
'   FinishPriceLookup.
'
' ERROR POLICY
'   An error puts everything back (AbandonPriceLookup) and is raised again.
'
' DEPENDENCIES
'   StartPriceLookup, PricesPending, FinishPriceLookup, AbandonPriceLookup.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.LookUpClosingPrices"

    Dim Deadline                As Date         'When to stop waiting
    Dim ErrorNumber             As Long         'The error to raise again
    Dim ErrorDescription        As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Put everything back on any error
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' START
'------------------------------------------------------------------------------
    'Refuse when the formulas cannot be written
        If Not StartPriceLookup(Problem) Then
            LookUpClosingPrices = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If

'------------------------------------------------------------------------------
' WAIT AND FINISH
'------------------------------------------------------------------------------
    'Let Excel hand the requests back while a price is awaited
        Deadline = VBA.Now + VBA.TimeSerial(0, 0, PRICE_WAIT_SECONDS)
        Do While PricesPending() And VBA.Now < Deadline
            DoEvents
        Loop
    'Write the rates, or put everything back
        LookUpClosingPrices = FinishPriceLookup(Priced, Without, Problem)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'The lookup is over
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, put everything back and raise it again
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        AbandonPriceLookup
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Function

Private Function LookUpEcbRates( _
    ByRef Priced As Long, _
    ByRef Without As String, _
    ByRef Problem As String, _
    ByRef Fixing As String) As String
'
'------------------------------------------------------------------------------
'                        WRITE THE ECB REFERENCE RATES
'------------------------------------------------------------------------------
' PURPOSE
'   Ask the ECB data portal for the euro reference rates of the currencies
'   of the FX table and of the reporting currency, on the reporting date or
'   the last fixing before it, cross them through the euro and write them
'   as the rates, with the reporting currency at 1.
'
' WHY THIS EXISTS
'   The ECB quotes every currency per 1 euro; a rate per 1 unit of the
'   reporting currency is the rate of the currency per euro divided by that
'   of the reporting currency per euro.
'
' INPUTS
'   Priced
'     Set to the rates written.
'
'   Without
'     Set to the currencies the ECB gave no rate for, separated by commas.
'
'   Problem
'     Set to why no rate was changed; "" otherwise.
'
'   Fixing
'     Set to the day of the latest fixing used, yyyy-mm-dd, when it is not
'     the reporting date; "" otherwise.
'
' RETURNS
'   "RESULT=PRICED; rates=N; without_price=M[; codes=A,B]; source=ECB
'   [; fixing=yyyy-mm-dd]", or "RESULT=REFUSED; reason=..." when no rate
'   was changed.
'
' BEHAVIOR
'   - Refuses without the names of the table and of the hidden cells, with
'     a reporting currency that is not three letters, a reporting date that
'     is not a date, or no currency with a pair
'   - Asks the ECB for the three-letter codes only, ECB_LOOKBACK_DAYS days
'     back at most, with one HTTPS request (EcbAnswer), and reads the
'     latest rate of each code on or before the reporting date
'     (EcbLatestRates)
'   - Refuses when the ECB has no rate of the reporting currency, no rate
'     at all, or when the reporting date, the reporting currency, a code or
'     any cell of the FX table (its fingerprint) changed while the answer
'     was awaited
'   - Writes each rate found and 1 for the reporting currency, then the
'     date, the source and the fingerprint of the table into the hidden
'     cells
'
' ERROR POLICY
'   An error after the first rate is written puts every rate and the hidden
'   cells back, then is raised again.
'
' DEPENDENCIES
'   ClosingPair, IsReportingRow, FxTableRows, ReportingCode, EcbRequestUrl,
'   EcbAnswer, EcbLatestRates, IndexOfCode, PutFxPrint, ProtectSheets;
'   M_Engine.FxTableFingerprint; M_Sheets.NamedCell; CORE_Util.SafeStr.
'
' NOTES
'   Params stays editable while the answer is awaited, so the inputs are
'   compared with those asked for before any rate is written.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.LookUpEcbRates"

    Dim Header                  As Range        'Header cell of the FX table
    Dim Rows                    As Long         'Currencies listed below it
    Dim RowIndex                As Long         'Row below it
    Dim PairIndex               As Long         'Row with a pair
    Dim CodeIndex               As Long         'Currency asked for
    Dim Count                   As Long         'Rows with a pair
    Dim PairRows()              As Long         'The rows with a pair
    Dim Codes()                 As String       'Their currencies
    Dim Kept()                  As Variant      'The rate each row held, as entered (Formula)
    Dim KeptDate                As Variant      'The date of the rates before
    Dim KeptSource              As Variant      'Their source before
    Dim KeptPrint               As Variant      'The fingerprint of the table as downloaded before
    Dim Reporting               As String       'The reporting currency
    Dim AsOfValue               As Variant      'The reporting date as the cell holds it
    Dim StartPrint              As String       'The fingerprint of the FX table before the request
    Dim AsOf                    As Date         'The reporting date
    Dim Asked()                 As String       'The currencies asked of the ECB
    Dim AskedCount              As Long         'How many
    Dim Answer                  As String       'What the ECB answered
    Dim PerEuro()               As Double       'The rate of each currency asked, per euro; 0 for none
    Dim Days()                  As Date         'The day of each
    Dim ReportingPer            As Double       'Units of the reporting currency per euro
    Dim CodePer                 As Double       'Units of a currency per euro
    Dim NewRates()              As Double       'The rate of each row; 0 for none
    Dim Latest                  As Date         'The latest fixing used
    Dim Written                 As Boolean      'A rate was written
    Dim Changed                 As Boolean      'An input changed while the answer was awaited
    Dim ReportRow               As Long         'The row of the reporting currency; 0 for none
    Dim ReportKept              As Variant      'Its rate before, as entered (Formula)
    Dim ErrorNumber             As Long         'The error to raise again
    Dim ErrorDescription        As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Put every rate back and raise again on any error
        On Error GoTo ErrorHandler
        Priced = 0
        Without = vbNullString
        Problem = vbNullString
        Fixing = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse without the table or the hidden cells
        Set Header = M_Sheets.NamedCell(NM_FX_TABLE)
        If Header Is Nothing Then
            Problem = "the workbook name '" & NM_FX_TABLE & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_DATE) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_DATE & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_SRC) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_SRC & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_FP) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_FP & "' is missing."
        End If
    'Refuse a reporting currency or a reporting date that cannot be asked for
        If VBA.Len(Problem) = 0 Then
            Reporting = ReportingCode()
            AsOfValue = M_Sheets.NamedCell(PRM_ASOF).Value2
            If Not Reporting Like "[A-Z][A-Z][A-Z]" Then
                Problem = "the reporting currency '" & Reporting & "' is not a three-letter code."
            ElseIf VBA.VarType(AsOfValue) <> vbDouble Then
                Problem = "the reporting date is not a date."
            End If
        End If
        If VBA.Len(Problem) > 0 Then
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
        AsOf = VBA.CDate(VBA.Int(AsOfValue))

'------------------------------------------------------------------------------
' LIST THE CURRENCIES
'------------------------------------------------------------------------------
    'Keep each row with a pair, its code and its rate, and the row of the reporting currency
        Rows = FxTableRows(Header)
        For RowIndex = 1 To Rows
            If VBA.Len(ClosingPair(Header, RowIndex)) > 0 Then
                Count = Count + 1
                ReDim Preserve PairRows(1 To Count)
                ReDim Preserve Codes(1 To Count)
                ReDim Preserve Kept(1 To Count)
                PairRows(Count) = RowIndex
                Codes(Count) = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(RowIndex, 0).Value2)))
                Kept(Count) = Header.Offset(RowIndex, FX_COL_RATE).Formula
            ElseIf ReportRow = 0 And IsReportingRow(Header, RowIndex) Then
                ReportRow = RowIndex
                ReportKept = Header.Offset(RowIndex, FX_COL_RATE).Formula
            End If
        Next RowIndex
        If Count = 0 Then
            Problem = "no currency of the FX table has a pair."
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
        KeptDate = M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2
        KeptSource = M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2
        KeptPrint = M_Sheets.NamedCell(NM_FX_PRICE_FP).Value2
    'Only three-letter codes go into the request: nothing else leaves the workbook
        ReDim Asked(1 To Count + 1)
        If Reporting <> "EUR" Then
            AskedCount = 1
            Asked(1) = Reporting
        End If
        For PairIndex = 1 To Count
            If Codes(PairIndex) Like "[A-Z][A-Z][A-Z]" And Codes(PairIndex) <> "EUR" Then
                If IndexOfCode(Asked, AskedCount, Codes(PairIndex)) = 0 Then
                    AskedCount = AskedCount + 1
                    Asked(AskedCount) = Codes(PairIndex)
                End If
            End If
        Next PairIndex
        If AskedCount = 0 Then
            Problem = "no currency of the FX table is a code the ECB could publish a rate for."
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
        ReDim Preserve Asked(1 To AskedCount)

'------------------------------------------------------------------------------
' ASK THE ECB
'------------------------------------------------------------------------------
    'One request, read into the latest rate of each code
        mRunning = True
        StartPrint = M_Engine.FxTableFingerprint()
        Answer = EcbAnswer(EcbRequestUrl(Asked, AsOf), Problem)
        If VBA.Len(Problem) = 0 Then
            If Not EcbLatestRates(Answer, Asked, AsOf, PerEuro, Days, Problem) Then
                If VBA.Len(Problem) = 0 Then Problem = "the answer of the ECB data portal could not be read."
            End If
        End If
        If VBA.Len(Problem) > 0 Then
            mRunning = False
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If

'------------------------------------------------------------------------------
' CROSS THROUGH THE EURO
'------------------------------------------------------------------------------
    'The reporting currency per euro, which every rate is divided by
        ReportingPer = 1#
        If Reporting <> "EUR" Then
            ReportingPer = PerEuro(IndexOfCode(Asked, AskedCount, Reporting))
            Latest = Days(IndexOfCode(Asked, AskedCount, Reporting))
            If ReportingPer <= 0# Then
                mRunning = False
                Problem = "the ECB published no reference rate of the reporting currency " & Reporting & " from " & _
                    VBA.Format$(AsOf - ECB_LOOKBACK_DAYS, "yyyy-mm-dd") & " to " & VBA.Format$(AsOf, "yyyy-mm-dd") & _
                    ", so no rate can be crossed through the euro."
                LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
                Exit Function
            End If
        End If
    'Each currency per euro, divided by the reporting currency per euro
        ReDim NewRates(1 To Count)
        For PairIndex = 1 To Count
            CodePer = 0#
            If Codes(PairIndex) = "EUR" Then
                CodePer = 1#
            Else
                CodeIndex = IndexOfCode(Asked, AskedCount, Codes(PairIndex))
                If CodeIndex > 0 Then
                    CodePer = PerEuro(CodeIndex)
                    If CodePer > 0# And Days(CodeIndex) > Latest Then Latest = Days(CodeIndex)
                End If
            End If
            If CodePer > 0# Then
                NewRates(PairIndex) = CodePer / ReportingPer
                Priced = Priced + 1
            Else
                Without = Without & VBA.IIf(VBA.Len(Without) > 0, ",", vbNullString) & Codes(PairIndex)
            End If
        Next PairIndex
        If Priced = 0 Then
            mRunning = False
            Without = vbNullString
            Problem = "the ECB published no reference rate for any currency of the FX table from " & _
                VBA.Format$(AsOf - ECB_LOOKBACK_DAYS, "yyyy-mm-dd") & " to " & VBA.Format$(AsOf, "yyyy-mm-dd") & "."
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If

'------------------------------------------------------------------------------
' CHECK THE INPUTS ARE THOSE ASKED FOR
'------------------------------------------------------------------------------
    'Params stays editable while the answer is awaited: the date, the codes and every rate must be as asked
        Changed = (M_Sheets.NamedCell(PRM_ASOF).Value2 <> AsOfValue) Or (ReportingCode() <> Reporting)
        If M_Engine.FxTableFingerprint() <> StartPrint Then Changed = True
        For PairIndex = 1 To Count
            If VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(Header.Offset(PairRows(PairIndex), 0).Value2))) <> _
                Codes(PairIndex) Then Changed = True
        Next PairIndex
        If ReportRow > 0 Then
            If Not IsReportingRow(Header, ReportRow) Then Changed = True
        End If
        If Changed Then
            mRunning = False
            Priced = 0
            Without = vbNullString
            Problem = "the reporting date, the reporting currency or the FX table was changed while the rates " & _
                "came in, so no rate was changed."
            LookUpEcbRates = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If

'------------------------------------------------------------------------------
' WRITE THE RATES
'------------------------------------------------------------------------------
    'Each rate found, then 1 for the reporting currency
        ProtectSheets
        For PairIndex = 1 To Count
            If NewRates(PairIndex) > 0# Then
                Written = True
                Header.Offset(PairRows(PairIndex), FX_COL_RATE).Value2 = NewRates(PairIndex)
                If gTestFault = "ecb-write" Then
                    Err.Raise ERR_INJECTED_FAULT, PROC_NAME, _
                        "Injected failure while the ECB rates are written."
                End If
            End If
        Next PairIndex
        If ReportRow > 0 Then
            Written = True
            Header.Offset(ReportRow, FX_COL_RATE).Value2 = 1#
        End If
    'The date, the source and the fingerprint of the table as downloaded
        M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2 = AsOfValue
        M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2 = FX_SOURCE_ECB
        PutFxPrint M_Engine.FxTableFingerprint()
        mRunning = False

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the rates, the currencies without one and the day of the fixing
        If Latest <> AsOf And Latest > 0 Then Fixing = VBA.Format$(Latest, "yyyy-mm-dd")
        LookUpEcbRates = "RESULT=PRICED; rates=" & Priced & "; without_price=" & _
            VBA.IIf(VBA.Len(Without) > 0, UBound(VBA.Split(Without, ",")) + 1, 0) & _
            VBA.IIf(VBA.Len(Without) > 0, "; codes=" & Without, vbNullString) & "; source=ECB" & _
            VBA.IIf(VBA.Len(Fixing) > 0, "; fixing=" & Fixing, vbNullString)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the header, then exit before the error handler
        Set Header = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error before any other call resets it
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
    'Put every rate and the hidden cells back
        On Error Resume Next
        If Written Then
            For PairIndex = 1 To Count
                Header.Offset(PairRows(PairIndex), FX_COL_RATE).Formula = Kept(PairIndex)
            Next PairIndex
            If ReportRow > 0 Then Header.Offset(ReportRow, FX_COL_RATE).Formula = ReportKept
            M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2 = KeptDate
            M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2 = KeptSource
            PutFxPrint KeptPrint
        End If
        mRunning = False
        Set Header = Nothing
        On Error GoTo 0
    'Raise the error again
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Function

Public Function EcbRequestUrl( _
    ByRef Codes() As String, _
    ByVal AsOf As Date) As String
'
'------------------------------------------------------------------------------
'                         BUILD THE REQUEST TO THE ECB
'------------------------------------------------------------------------------
' PURPOSE
'   The address of the daily euro reference rates of Codes, from
'   ECB_LOOKBACK_DAYS days before AsOf to AsOf, as CSV.
'
' WHY THIS EXISTS
'   The request carries the currency codes and two dates only; the tests
'   check the address without a connection.
'
' INPUTS
'   Codes
'     The three-letter codes asked for, from index 1.
'
'   AsOf
'     The reporting date.
'
' RETURNS
'   ECB_EXR_URL, the codes joined by "+", ".EUR.SP00.A", the period and
'   "&format=csvdata&detail=dataonly".
'
' BEHAVIOR
'   Builds the text; sends nothing.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ECB_EXR_URL and ECB_LOOKBACK_DAYS of CORE_Config.
'
' NOTES
'   For EUR reporting on 2026-09-30 with USD and GBP:
'       https://data-api.ecb.europa.eu/service/data/EXR/D.USD+GBP.EUR.SP00.A
'       ?startPeriod=2026-09-23&endPeriod=2026-09-30&format=csvdata
'       &detail=dataonly
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The codes, the period and the format
        EcbRequestUrl = ECB_EXR_URL & VBA.Join(Codes, "+") & ".EUR.SP00.A?startPeriod=" & _
            VBA.Format$(AsOf - ECB_LOOKBACK_DAYS, "yyyy-mm-dd") & "&endPeriod=" & VBA.Format$(AsOf, "yyyy-mm-dd") & _
            "&format=csvdata&detail=dataonly"

End Function

Private Function EcbAnswer( _
    ByVal Url As String, _
    ByRef Problem As String) As String
'
'------------------------------------------------------------------------------
'                           ASK THE ECB DATA PORTAL
'------------------------------------------------------------------------------
' PURPOSE
'   Send one GET request to Url over HTTPS and return the answer of the ECB
'   data portal, waiting PRICE_WAIT_SECONDS at most.
'
' WHY THIS EXISTS
'   The ECB reference rates are the one source Download prices reaches
'   over the network; nothing but the address leaves the workbook.
'
' INPUTS
'   Url
'     The address of EcbRequestUrl.
'
'   Problem
'     Set to why there is no answer; "" otherwise.
'
' RETURNS
'   The text of the answer; "" when the portal has no data (HTTP 404) or
'   on a problem.
'
' BEHAVIOR
'   - Refuses an address that is not HTTPS
'   - Sends the request with MSXML2.XMLHTTP.6.0, asynchronously, and waits
'     with DoEvents until it is answered or the wait is over
'   - Turns a network failure, a timeout and an HTTP status other than 200
'     and 404 into Problem
'
' ERROR POLICY
'   Never raises: every failure is a Problem.
'
' DEPENDENCIES
'   EcbUnreachable; the test seams gTestFault and gTestEcbAnswer.
'
' NOTES
'   With gTestFault "ecb-answer" or "ecb-write" the answer is
'   gTestEcbAnswer; "ecb-edit" also moves the reporting date, and
'   "ecb-edit-rate" writes 1.2 as the rate of the second row, as an edit
'   while the answer is awaited; "ecb-offline", "ecb-http" and
'   "ecb-timeout" give the problem of each failure. Nothing is sent then.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.EcbAnswer"

    Dim Request                 As Object       'MSXML2.XMLHTTP
    Dim Deadline                As Date         'When to stop waiting
    Dim Status                  As Long         'The HTTP status
    Dim Failure                 As String       'What the request reported

'------------------------------------------------------------------------------
' TEST SEAMS
'------------------------------------------------------------------------------
    'Answer from the test seam, sending nothing
        Problem = vbNullString
        Select Case gTestFault
            Case "ecb-answer", "ecb-write"
                EcbAnswer = gTestEcbAnswer
                Exit Function
            Case "ecb-edit"
                EcbAnswer = gTestEcbAnswer
                M_Sheets.NamedCell(PRM_ASOF).Value2 = M_Sheets.NamedCell(PRM_ASOF).Value2 + 1
                Exit Function
            Case "ecb-edit-rate"
                EcbAnswer = gTestEcbAnswer
                M_Sheets.NamedCell(NM_FX_TABLE).Offset(2, FX_COL_RATE).Value2 = 1.2
                Exit Function
            Case "ecb-offline"
                Problem = EcbUnreachable("the server name could not be resolved")
                Exit Function
            Case "ecb-http"
                Problem = "the ECB data portal answered HTTP 503 (Service Unavailable). Try again later."
                Exit Function
            Case "ecb-timeout"
                Problem = "the ECB data portal did not answer within " & PRICE_WAIT_SECONDS & " seconds. " & _
                    "Check the connection and try again."
                Exit Function
            Case Else
        End Select

'------------------------------------------------------------------------------
' SEND THE REQUEST
'------------------------------------------------------------------------------
    'Send nothing to an address that is not HTTPS
        If VBA.LCase$(VBA.Left$(Url, 8)) <> "https://" Then
            Problem = "the address of the ECB data portal is not HTTPS, so nothing was sent."
            Exit Function
        End If
    'Create the request; an Excel without it cannot look up
        On Error Resume Next
        Set Request = VBA.CreateObject("MSXML2.XMLHTTP.6.0")
        If Request Is Nothing Then
            Err.Clear
            On Error GoTo 0
            Problem = "this Excel cannot send a web request (MSXML2.XMLHTTP is missing), so no rate was looked up."
            Exit Function
        End If
    'Send it without a cached answer
        Request.Open "GET", Url, True
        Request.setRequestHeader "Cache-Control", "no-cache"
        Request.setRequestHeader "If-Modified-Since", "Sat, 01 Jan 2000 00:00:00 GMT"
        Request.send
        If Err.Number <> 0 Then
            Failure = Err.Description
            Err.Clear
            On Error GoTo 0
            Problem = EcbUnreachable(Failure)
            Set Request = Nothing
            Exit Function
        End If

'------------------------------------------------------------------------------
' WAIT FOR THE ANSWER
'------------------------------------------------------------------------------
    'Wait until it is answered or the wait is over
        Deadline = VBA.Now + VBA.TimeSerial(0, 0, PRICE_WAIT_SECONDS)
        Do While Request.readyState <> 4
            If VBA.Now >= Deadline Then
                Request.abort
                Err.Clear
                On Error GoTo 0
                Problem = "the ECB data portal did not answer within " & PRICE_WAIT_SECONDS & " seconds. " & _
                    "Check the connection and try again."
                Set Request = Nothing
                Exit Function
            End If
            DoEvents
        Loop
        Status = Request.Status
        If Err.Number <> 0 Then
            Failure = Err.Description
            Err.Clear
            On Error GoTo 0
            Problem = EcbUnreachable(Failure)
            Set Request = Nothing
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ THE ANSWER
'------------------------------------------------------------------------------
    'Windows reports a request that did not reach the server as 0, or 12000 and above
        Select Case Status
            Case 200
                EcbAnswer = Request.responseText
            Case 404
                EcbAnswer = vbNullString
            Case 0, 12000 To 12999
                Problem = EcbUnreachable(VBA.IIf(Status = 0, "no answer", "network error " & Status))
            Case Else
                Problem = "the ECB data portal answered HTTP " & Status & _
                    VBA.IIf(VBA.Len(CORE_Util.SafeStr(Request.statusText)) > 0, _
                    " (" & CORE_Util.SafeStr(Request.statusText) & ")", vbNullString) & ". Try again later."
        End Select
        If Err.Number <> 0 And VBA.Len(Problem) = 0 Then
            EcbAnswer = vbNullString
            Problem = EcbUnreachable(Err.Description)
        End If
        Err.Clear
        On Error GoTo 0
        Set Request = Nothing

End Function

Private Function EcbUnreachable(ByVal Failure As String) As String

'
'------------------------------------------------------------------------------
'                       SAY THE ECB COULD NOT BE REACHED
'------------------------------------------------------------------------------
' PURPOSE
'   The problem of a request that did not reach the ECB data portal, with
'   what the request reported.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the failure and the host the network must let through
        EcbUnreachable = "the ECB data portal could not be reached (" & _
            VBA.Trim$(VBA.Replace(Failure, vbCrLf, " ")) & _
            "). Check the connection, and that the network lets Excel reach data-api.ecb.europa.eu."

End Function

Public Function EcbLatestRates( _
    ByVal Answer As String, _
    ByRef Codes() As String, _
    ByVal AsOf As Date, _
    ByRef PerEuro() As Double, _
    ByRef Days() As Date, _
    ByRef Problem As String) As Boolean
'
'------------------------------------------------------------------------------
'                    READ THE LATEST ECB RATE OF EACH CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Read the CSV answer of the ECB data portal into the latest rate per
'   euro of each code of Codes on or before AsOf, with its day.
'
' WHY THIS EXISTS
'   The answer lists every fixing of the period; the rate used is the last
'   one on or before the reporting date. A malformed answer must change no
'   rate.
'
' INPUTS
'   Answer
'     The CSV text: a header line with CURRENCY, TIME_PERIOD and OBS_VALUE,
'     and CURRENCY_DENOM when present, then one line per fixing.
'
'   Codes
'     The codes asked for, from index 1.
'
'   AsOf
'     The reporting date.
'
'   PerEuro
'     Set to the rate of each code per euro; 0 for none.
'
'   Days
'     Set to the day of each rate.
'
'   Problem
'     Set to why the answer cannot be used; "" otherwise.
'
' RETURNS
'   True when the answer was read, an empty answer included; False with
'   Problem set when it is malformed.
'
' BEHAVIOR
'   - Finds the columns by the names of the header line
'   - Refuses a line with an unclosed quote, a number of fields other than
'     the header's, a rate not against the euro, a date that is not
'     yyyy-mm-dd or does not exist, or a rate that is not a number above
'     zero; a blank or NaN rate is no fixing
'   - Keeps, per code, the rate of the latest day on or before AsOf
'
' ERROR POLICY
'   Never raises on a malformed answer: it returns False with Problem.
'
' DEPENDENCIES
'   CsvLineFields, IndexOfCode, IsDecimalText, EcbMalformed.
'
' NOTES
'   Public so that the tests read sample answers without a connection.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.EcbLatestRates"

    Dim Lines                   As Variant      'The lines of the answer
    Dim Fields                  As Variant      'The fields of a line
    Dim LineIndex               As Long         'Line
    Dim HeaderLine              As Long         'The line of the header; -1 before it is found
    Dim CodeCol                 As Long         'Column CURRENCY; -1 for none
    Dim DenomCol                As Long         'Column CURRENCY_DENOM; -1 for none
    Dim DayCol                  As Long         'Column TIME_PERIOD; -1 for none
    Dim ValueCol                As Long         'Column OBS_VALUE; -1 for none
    Dim HeaderLast              As Long         'The last field of the header
    Dim FieldIndex              As Long         'Column
    Dim CodeIndex               As Long         'Currency
    Dim DayText                 As String       'A date as text
    Dim ValueText               As String       'A rate as text
    Dim FixingDay               As Date         'A date
    Dim Missing                 As String       'A column the header lacks

'------------------------------------------------------------------------------
' FIND THE HEADER
'------------------------------------------------------------------------------
    'The first line that is not blank; an empty answer has no rate
        Problem = vbNullString
        ReDim PerEuro(LBound(Codes) To UBound(Codes))
        ReDim Days(LBound(Codes) To UBound(Codes))
        Lines = VBA.Split(VBA.Replace(Answer, vbCr, vbNullString), vbLf)
        HeaderLine = -1
        For LineIndex = LBound(Lines) To UBound(Lines)
            If VBA.Len(VBA.Trim$(Lines(LineIndex))) > 0 Then
                HeaderLine = LineIndex
                Exit For
            End If
        Next LineIndex
        If HeaderLine < 0 Then
            EcbLatestRates = True
            Exit Function
        End If
    'The columns, by their names
        Fields = CsvLineFields(VBA.CStr(Lines(HeaderLine)))
        CodeCol = -1
        DenomCol = -1
        DayCol = -1
        ValueCol = -1
        If Not VBA.IsEmpty(Fields) Then
            HeaderLast = UBound(Fields)
            For FieldIndex = LBound(Fields) To UBound(Fields)
                Select Case VBA.UCase$(VBA.Trim$(Fields(FieldIndex)))
                    Case "CURRENCY"
                        CodeCol = FieldIndex
                    Case "CURRENCY_DENOM"
                        DenomCol = FieldIndex
                    Case "TIME_PERIOD"
                        DayCol = FieldIndex
                    Case "OBS_VALUE"
                        ValueCol = FieldIndex
                    Case Else
                End Select
            Next FieldIndex
        End If
        If CodeCol < 0 Then
            Missing = "CURRENCY"
        ElseIf DayCol < 0 Then
            Missing = "TIME_PERIOD"
        ElseIf ValueCol < 0 Then
            Missing = "OBS_VALUE"
        End If
        If VBA.Len(Missing) > 0 Then
            Problem = "the answer of the ECB data portal is not the CSV expected: its first line has no column " & _
                Missing & "."
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ THE FIXINGS
'------------------------------------------------------------------------------
    'Each line: its code, its day and its rate, checked before any is kept
        For LineIndex = HeaderLine + 1 To UBound(Lines)
            If VBA.Len(VBA.Trim$(Lines(LineIndex))) > 0 Then
                Fields = CsvLineFields(VBA.CStr(Lines(LineIndex)))
                If VBA.IsEmpty(Fields) Then
                    Problem = EcbMalformed(LineIndex + 1, "a quote is not closed")
                    Exit Function
                End If
                If UBound(Fields) <> HeaderLast Then
                    Problem = EcbMalformed(LineIndex + 1, "it has " & (UBound(Fields) + 1) & " fields, the header " & _
                        (HeaderLast + 1))
                    Exit Function
                End If
                If DenomCol >= 0 Then
                    If VBA.UCase$(VBA.Trim$(Fields(DenomCol))) <> "EUR" Then
                        Problem = EcbMalformed(LineIndex + 1, "the rate is not against the euro")
                        Exit Function
                    End If
                End If
                CodeIndex = IndexOfCode(Codes, UBound(Codes), VBA.UCase$(VBA.Trim$(Fields(CodeCol))))
                If CodeIndex > 0 Then
                    DayText = VBA.Trim$(Fields(DayCol))
                    If Not DayText Like "####-##-##" Then
                        Problem = EcbMalformed(LineIndex + 1, "the date '" & DayText & "' is not yyyy-mm-dd")
                        Exit Function
                    End If
                    FixingDay = VBA.DateSerial(VBA.CInt(VBA.Left$(DayText, 4)), VBA.CInt(VBA.Mid$(DayText, 6, 2)), _
                        VBA.CInt(VBA.Right$(DayText, 2)))
                    If VBA.Format$(FixingDay, "yyyy-mm-dd") <> DayText Then
                        Problem = EcbMalformed(LineIndex + 1, "the date '" & DayText & "' does not exist")
                        Exit Function
                    End If
                    ValueText = VBA.Trim$(Fields(ValueCol))
                    If VBA.Len(ValueText) > 0 And VBA.UCase$(ValueText) <> "NAN" Then
                        If Not IsDecimalText(ValueText) Then
                            Problem = EcbMalformed(LineIndex + 1, "the rate '" & ValueText & "' is not a number")
                            Exit Function
                        End If
                        If VBA.Val(ValueText) <= 0# Then
                            Problem = EcbMalformed(LineIndex + 1, "the rate '" & ValueText & "' is not above zero")
                            Exit Function
                        End If
                        If FixingDay <= AsOf And FixingDay > Days(CodeIndex) Then
                            PerEuro(CodeIndex) = VBA.Val(ValueText)
                            Days(CodeIndex) = FixingDay
                        End If
                    End If
                End If
            End If
        Next LineIndex
        EcbLatestRates = True

End Function

Private Function EcbMalformed( _
    ByVal LineNumber As Long, _
    ByVal What As String) As String
'
'------------------------------------------------------------------------------
'                  SAY A LINE OF THE ECB ANSWER IS MALFORMED
'------------------------------------------------------------------------------
' PURPOSE
'   The problem of a malformed line of the answer of the ECB data portal.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the line and what is wrong with it
        EcbMalformed = "line " & LineNumber & " of the answer of the ECB data portal is malformed: " & What & _
            ", so no rate was used."

End Function

Private Function IndexOfCode( _
    ByRef Codes() As String, _
    ByVal Last As Long, _
    ByVal Code As String) As Long
'
'------------------------------------------------------------------------------
'                            FIND A CODE IN A LIST
'------------------------------------------------------------------------------
' PURPOSE
'   The index of Code in Codes(1 To Last); 0 when it is not there.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeIndex               As Long         'Index

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The first index that holds the code
        For CodeIndex = 1 To Last
            If Codes(CodeIndex) = Code Then
                IndexOfCode = CodeIndex
                Exit Function
            End If
        Next CodeIndex

End Function

Private Function IsDecimalText(ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                  TELL A DECIMAL NUMBER WRITTEN WITH A POINT
'------------------------------------------------------------------------------
' PURPOSE
'   True for digits with at most one decimal point inside them, as the ECB
'   writes its rates; Val reads them whatever the locale.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharIndex               As Long         'Character
    Dim Character               As String       'One character
    Dim Points                  As Long         'Decimal points seen

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Digits and one point at most, not at either end
        If VBA.Len(Text) = 0 Or VBA.Left$(Text, 1) = "." Or VBA.Right$(Text, 1) = "." Then Exit Function
        For CharIndex = 1 To VBA.Len(Text)
            Character = VBA.Mid$(Text, CharIndex, 1)
            If Character = "." Then
                Points = Points + 1
            ElseIf Character < "0" Or Character > "9" Then
                Exit Function
            End If
        Next CharIndex
        IsDecimalText = (Points <= 1)

End Function

Private Function CsvLineFields(ByVal LineText As String) As Variant

'
'------------------------------------------------------------------------------
'                       SPLIT A CSV LINE INTO ITS FIELDS
'------------------------------------------------------------------------------
' PURPOSE
'   Split one line of the CSV answer of the ECB into its fields.
'
' WHY THIS EXISTS
'   A field of the answer can be quoted and hold a comma or a doubled
'   quote, which Split cannot read.
'
' INPUTS
'   LineText
'     One line, without its line break.
'
' RETURNS
'   The fields, from index 0, without their quotes; Empty when a quote is
'   not closed.
'
' BEHAVIOR
'   Reads the line character by character; a comma outside quotes ends a
'   field, a doubled quote inside them is one quote.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.CsvLineFields"

    Dim Result()                As String       'The fields
    Dim Count                   As Long         'Fields found
    Dim Current                 As String       'The field being read
    Dim Quoted                  As Boolean      'Inside quotes
    Dim CharIndex               As Long         'Character
    Dim Character               As String       'One character

'------------------------------------------------------------------------------
' SPLIT
'------------------------------------------------------------------------------
    'Read each character, inside or outside quotes
        ReDim Result(0 To 0)
        CharIndex = 1
        Do While CharIndex <= VBA.Len(LineText)
            Character = VBA.Mid$(LineText, CharIndex, 1)
            If Quoted Then
                If Character = """" Then
                    If VBA.Mid$(LineText, CharIndex + 1, 1) = """" Then
                        Current = Current & """"
                        CharIndex = CharIndex + 1
                    Else
                        Quoted = False
                    End If
                Else
                    Current = Current & Character
                End If
            ElseIf Character = """" Then
                Quoted = True
            ElseIf Character = "," Then
                ReDim Preserve Result(0 To Count)
                Result(Count) = Current
                Count = Count + 1
                Current = vbNullString
            Else
                Current = Current & Character
            End If
            CharIndex = CharIndex + 1
        Loop
    'An unclosed quote is no line
        If Quoted Then Exit Function
        ReDim Preserve Result(0 To Count)
        Result(Count) = Current
        CsvLineFields = Result

End Function

Private Function StartPriceLookup(ByRef Problem As String) As Boolean

'
'------------------------------------------------------------------------------
'                       START A LOOKUP OF CLOSING PRICES
'------------------------------------------------------------------------------
' PURPOSE
'   Keep the rates and the hidden cells as they are, then write the
'   STOCKHISTORY formula of each pair into the hidden scratch column, with
'   automatic calculation, so that Excel asks for the prices.
'
' WHY THIS EXISTS
'   The prices come through formulas that Excel evaluates when no macro
'   runs; what was there before is kept so that a failed lookup changes
'   nothing.
'
' INPUTS
'   Problem
'     Set to why the lookup did not start; "" otherwise.
'
' RETURNS
'   True when the formulas are written and the lookup runs; False with
'   Problem set otherwise.
'
' BEHAVIOR
'   - Refuses without the names of the table and of the hidden cells, or
'     without a currency with a pair
'   - Keeps, in the module state, each row with a pair, its pair and its
'     rate, the row of the reporting currency and its rate, the hidden
'     cells, the reporting date, the fingerprint of the FX table and the
'     calculation mode
'   - Sets mRunning and mPriceActive, turns calculation to automatic,
'     empties the scratch column and writes each formula with Formula2
'   - An Excel that refuses Formula2 has no STOCKHISTORY: everything is put
'     back and the lookup is refused
'
' ERROR POLICY
'   An error puts everything back (AbandonPriceLookup) and is raised again.
'
' DEPENDENCIES
'   FxTableRows, ClosingPair, IsReportingRow, PriceFormula,
'   ClearPriceScratch, AbandonPriceLookup, ProtectSheets; the test seam
'   gTestFault.
'
' NOTES
'   Formula2 is set with CallByName, late bound, so that the module
'   compiles in an Excel without it. With gTestFault "prices-unavailable"
'   no formula is written; "prices-name-error", "prices-fixed" and
'   "prices-none" write formulas that stand in for STOCKHISTORY.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.StartPriceLookup"

    Dim RowIndex                As Long         'Row below the header
    Dim PairIndex               As Long         'Row with a pair
    Dim PriceCell               As Range        'A scratch cell
    Dim Formula                 As String       'The formula written into a scratch cell
    Dim Refused                 As Boolean      'The formula could not be written
    Dim ErrorNumber             As Long         'The error to raise again
    Dim ErrorDescription        As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Put everything back and raise again on any error
        On Error GoTo ErrorHandler
        Problem = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse without the table or the hidden cells
        Set mPriceHeader = M_Sheets.NamedCell(NM_FX_TABLE)
        If mPriceHeader Is Nothing Then
            Problem = "the workbook name '" & NM_FX_TABLE & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_DATE) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_DATE & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_SRC) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_SRC & "' is missing."
        ElseIf M_Sheets.NamedCell(NM_FX_PRICE_FP) Is Nothing Then
            Problem = "the workbook name '" & NM_FX_PRICE_FP & "' is missing."
        End If
        If VBA.Len(Problem) > 0 Then
            Set mPriceHeader = Nothing
            Exit Function
        End If

'------------------------------------------------------------------------------
' KEEP WHAT IS THERE
'------------------------------------------------------------------------------
    'Each row with a pair, its pair and its rate, and the row of the reporting currency
        mPriceLast = FxTableRows(mPriceHeader)
        mPriceCount = 0
        mPriceReportRow = 0
        If mPriceLast > 0 Then
            ReDim mPriceRows(1 To mPriceLast)
            ReDim mPricePairs(1 To mPriceLast)
            ReDim mPriceKept(1 To mPriceLast)
        End If
        For RowIndex = 1 To mPriceLast
            If VBA.Len(ClosingPair(mPriceHeader, RowIndex)) > 0 Then
                mPriceCount = mPriceCount + 1
                mPriceRows(mPriceCount) = RowIndex
                mPricePairs(mPriceCount) = ClosingPair(mPriceHeader, RowIndex)
                mPriceKept(mPriceCount) = mPriceHeader.Offset(RowIndex, FX_COL_RATE).Formula
            ElseIf mPriceReportRow = 0 And IsReportingRow(mPriceHeader, RowIndex) Then
                mPriceReportRow = RowIndex
                mPriceReportKept = mPriceHeader.Offset(RowIndex, FX_COL_RATE).Formula
            End If
        Next RowIndex
        If mPriceCount = 0 Then
            Problem = "no currency of the FX table has a pair."
            Set mPriceHeader = Nothing
            Exit Function
        End If
    'The hidden cells, the reporting date and the calculation mode
        mPriceKeptDate = M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2
        mPriceKeptSource = M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2
        mPriceKeptPrint = M_Sheets.NamedCell(NM_FX_PRICE_FP).Value2
        mPriceAsOf = M_Sheets.NamedCell(PRM_ASOF).Value2
        mPriceStartPrint = M_Engine.FxTableFingerprint()

'------------------------------------------------------------------------------
' START THE LOOKUP
'------------------------------------------------------------------------------
    'Refuse a second operation, then turn calculation to automatic
        mRunning = True
        mPriceActive = True
        mPriceWritten = False
        mPriceMode = Application.Calculation
        ProtectSheets
        Application.Calculation = xlCalculationAutomatic

'------------------------------------------------------------------------------
' WRITE THE FORMULAS
'------------------------------------------------------------------------------
    'One formula per pair; a refusal means no STOCKHISTORY
        ClearPriceScratch
        On Error Resume Next
        For PairIndex = 1 To mPriceCount
            Refused = (gTestFault = "prices-unavailable")
            If Not Refused Then
                Set PriceCell = mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_PRICE)
                Formula = PriceFormula(mPricePairs(PairIndex))
                Select Case gTestFault
                    Case "prices-name-error"
                        Formula = "=#NAME?"
                    Case "prices-fixed"
                        Formula = VBA.IIf(PairIndex = 1, "=NA()", "=2")
                    Case "prices-none"
                        Formula = "=NA()"
                    Case Else
                End Select
                VBA.CallByName PriceCell, "Formula2", VbLet, Formula
                Refused = (Err.Number <> 0)
            End If
            If Refused Then Exit For
        Next PairIndex
        Err.Clear
        On Error GoTo ErrorHandler
        If Refused Then
            AbandonPriceLookup
            Problem = "STOCKHISTORY is not available in this Excel (Microsoft 365 is needed), so no price was " & _
                "looked up."
            Set PriceCell = Nothing
            Exit Function
        End If
    'Start the clock of the wait
        mPriceStarted = VBA.Now
        mPriceDeadline = VBA.Now + VBA.TimeSerial(0, 0, PRICE_WAIT_SECONDS)
        StartPriceLookup = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the cell, then exit before the error handler
        Set PriceCell = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, put everything back and raise it again
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        Set PriceCell = Nothing
        AbandonPriceLookup
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Function

Private Function FinishPriceLookup( _
    ByRef Priced As Long, _
    ByRef Without As String, _
    ByRef Problem As String) As String
'
'------------------------------------------------------------------------------
'                    WRITE THE CLOSING PRICES AS THE RATES
'------------------------------------------------------------------------------
' PURPOSE
'   Read the prices of the scratch column and write each one above zero as
'   the rate of its row, with the reporting currency at 1, then the date,
'   the source and the fingerprint into the hidden cells; or put everything
'   back when no price can be used.
'
' WHY THIS EXISTS
'   The end of a lookup, whether the timer or LookUpClosingPrices ends it.
'
' INPUTS
'   Priced
'     Set to the rates written.
'
'   Without
'     Set to the currencies with no price, separated by commas.
'
'   Problem
'     Set to why no rate was changed; "" otherwise.
'
' RETURNS
'   "RESULT=PRICED; rates=N; without_price=M[; codes=A,B]", or
'   "RESULT=REFUSED; reason=..." when no rate was changed.
'
' BEHAVIOR
'   - Refuses when a scratch cell shows #NAME? (no STOCKHISTORY), or when
'     the reporting date, the reporting currency, a code or any cell of
'     the FX table (its fingerprint) changed while the prices came in
'   - Writes each price above zero; a row without one keeps its rate and
'     is listed
'   - Refuses when no price came, saying what the first scratch cell
'     showed and whether the wait ran out
'   - Empties the scratch column and restores the calculation mode
'
' ERROR POLICY
'   An error puts everything back (AbandonPriceLookup) and is raised again.
'
' DEPENDENCIES
'   PricesPending, CellErrorNumber, ScratchState, ClosingPair,
'   IsReportingRow, AbandonPriceLookup, ReleasePriceLookup, PutFxPrint;
'   M_Engine.FxTableFingerprint.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.FinishPriceLookup"

    Dim PairIndex               As Long         'Row with a pair
    Dim Found                   As Variant      'What a scratch cell returned; Empty when no price
    Dim Unavailable             As Boolean      'A formula evaluated to #NAME?: STOCKHISTORY is unknown
    Dim Changed                 As Boolean      'An input changed while the data came in
    Dim TimedOut                As Boolean      'A price was still awaited
    Dim FirstState              As String       'What the first scratch cell returned
    Dim CalcText                As String       'The calculation state
    Dim Code                    As String       'A currency
    Dim ErrorNumber             As Long         'The error to raise again
    Dim ErrorDescription        As String       'Its description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Put everything back on any error
        Priced = 0
        Without = vbNullString
        Problem = vbNullString
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CHECK THE LOOKUP
'------------------------------------------------------------------------------
    'What the wait ended on, for the message
        TimedOut = PricesPending()
        Select Case Application.CalculationState
            Case xlDone
                CalcText = "done"
            Case xlCalculating
                CalcText = "calculating"
            Case Else
                CalcText = "pending"
        End Select
        FirstState = ScratchState(mPriceHeader.Offset(mPriceRows(1), FX_COL_PRICE).Value2)
    'An Excel that takes the formula but does not know STOCKHISTORY returns #NAME?
        For PairIndex = 1 To mPriceCount
            Found = mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_PRICE).Value2
            If VBA.IsError(Found) Then
                If CellErrorNumber(Found) = 2029 Then Unavailable = True
            End If
        Next PairIndex
    'The reporting date, the pairs and every rate must still be the ones asked for
        Changed = (M_Sheets.NamedCell(PRM_ASOF).Value2 <> mPriceAsOf)
        If M_Engine.FxTableFingerprint() <> mPriceStartPrint Then Changed = True
        For PairIndex = 1 To mPriceCount
            If ClosingPair(mPriceHeader, mPriceRows(PairIndex)) <> mPricePairs(PairIndex) Then Changed = True
        Next PairIndex
        If mPriceReportRow > 0 Then
            If Not IsReportingRow(mPriceHeader, mPriceReportRow) Then Changed = True
        End If
        If Unavailable Or Changed Then
            If Unavailable Then
                Problem = "STOCKHISTORY is not available in this Excel (Microsoft 365 is needed), so no price was " & _
                    "looked up."
            Else
                Problem = "the reporting date, the reporting currency or the FX table was changed while the " & _
                    "prices came in, so no rate was changed."
            End If
            AbandonPriceLookup
            FinishPriceLookup = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If

'------------------------------------------------------------------------------
' WRITE THE RATES
'------------------------------------------------------------------------------
    'Each price above zero; a row without one keeps its rate
        For PairIndex = 1 To mPriceCount
            Found = mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_PRICE).Value2
            If VBA.VarType(Found) = vbDouble Then
                If Found <= 0# Then Found = Empty
            Else
                Found = Empty
            End If
            If VBA.IsEmpty(Found) Then
                Code = VBA.UCase$(VBA.Trim$(CORE_Util.SafeStr(mPriceHeader.Offset(mPriceRows(PairIndex), 0).Value2)))
                Without = Without & VBA.IIf(VBA.Len(Without) > 0, ",", vbNullString) & Code
            Else
                mPriceWritten = True
                mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_RATE).Value2 = Found
                Priced = Priced + 1
            End If
        Next PairIndex
    'No price at all: no rate and no date changes
        If Priced = 0 Then
            If TimedOut Then
                Problem = "no price came within " & PRICE_WAIT_SECONDS & " seconds (the first, " & mPricePairs(1) & _
                    ", showed " & FirstState & "; the calculation was " & CalcText & "). Check the connection and " & _
                    "try again."
            Else
                Problem = "no price came for any currency (the first, " & mPricePairs(1) & ", returned " & _
                    FirstState & "). Check the connection and that this Excel can look up prices."
            End If
            AbandonPriceLookup
            FinishPriceLookup = "RESULT=REFUSED; reason=" & Problem
            Exit Function
        End If
    'The reporting currency is 1 unit of itself, as a run requires
        If mPriceReportRow > 0 Then mPriceHeader.Offset(mPriceReportRow, FX_COL_RATE).Value2 = 1#
    'The date, the source and the fingerprint of the table as downloaded
        M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2 = mPriceAsOf
        M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2 = FX_SOURCE_CLOSING
        PutFxPrint M_Engine.FxTableFingerprint()
        ReleasePriceLookup

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the rates and the currencies without one
        FinishPriceLookup = "RESULT=PRICED; rates=" & Priced & "; without_price=" & _
            VBA.IIf(VBA.Len(Without) > 0, UBound(VBA.Split(Without, ",")) + 1, 0) & _
            VBA.IIf(VBA.Len(Without) > 0, "; codes=" & Without, vbNullString)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'The lookup is over
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, put everything back and raise it again
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        AbandonPriceLookup
        Err.Raise ErrorNumber, PROC_NAME, ErrorDescription

End Function

Private Sub AbandonPriceLookup()

'
'------------------------------------------------------------------------------
'                        PUT BACK WHAT A LOOKUP CHANGED
'------------------------------------------------------------------------------
' PURPOSE
'   Put back every rate and hidden cell a running lookup wrote, then end
'   it (ReleasePriceLookup). Never raises.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PairIndex               As Long         'Row with a pair

'------------------------------------------------------------------------------
' PUT BACK
'------------------------------------------------------------------------------
    'Every rate and hidden cell written, then end the lookup
        On Error Resume Next
        If mPriceActive And mPriceWritten Then
            For PairIndex = 1 To mPriceCount
                mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_RATE).Formula = mPriceKept(PairIndex)
            Next PairIndex
            If mPriceReportRow > 0 Then mPriceHeader.Offset(mPriceReportRow, FX_COL_RATE).Formula = mPriceReportKept
            M_Sheets.NamedCell(NM_FX_PRICE_DATE).Value2 = mPriceKeptDate
            M_Sheets.NamedCell(NM_FX_PRICE_SRC).Value2 = mPriceKeptSource
            PutFxPrint mPriceKeptPrint
        End If
        ReleasePriceLookup

End Sub

Private Sub ReleasePriceLookup()

'
'------------------------------------------------------------------------------
'                        END A LOOKUP OF CLOSING PRICES
'------------------------------------------------------------------------------
' PURPOSE
'   Cancel the timer, empty the scratch column, restore the calculation
'   mode, the status bar and the re-entry flag. Never raises.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'The timer, the scratch column and the calculation mode
        On Error Resume Next
        CancelPricePoll
        If mPriceActive Then
            ClearPriceScratch
            Application.Calculation = mPriceMode
        End If
    'The flags and the status bar
        mPriceActive = False
        mRunning = False
        Application.StatusBar = False
        Set mPriceHeader = Nothing

End Sub

Private Sub SchedulePricePoll()

'
'------------------------------------------------------------------------------
'                           RUN THE POLL IN A SECOND
'------------------------------------------------------------------------------
' PURPOSE
'   Schedule PollClosingPrices one second from now, by its full name in
'   this workbook, so that another open workbook is never asked.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SCHEDULE
'------------------------------------------------------------------------------
    'Keep the time and the name, to cancel it
        mPollAt = VBA.Now + VBA.TimeSerial(0, 0, 1)
        mPollName = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!M_Main.PollClosingPrices"
        Application.OnTime mPollAt, mPollName

End Sub

Private Sub CancelPricePoll()

'
'------------------------------------------------------------------------------
'                               CANCEL THE POLL
'------------------------------------------------------------------------------
' PURPOSE
'   Cancel the scheduled PollClosingPrices, if any. Never raises.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'Ask Excel to drop the scheduled run, then forget it
        On Error Resume Next
        If mPollAt <> 0 Then Application.OnTime mPollAt, mPollName, , False
        On Error GoTo 0
        mPollAt = 0
        mPollName = vbNullString

End Sub

Private Function PriceFormula(ByVal Pair As String) As String

'
'------------------------------------------------------------------------------
'                         BUILD THE FORMULA OF A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   The STOCKHISTORY formula of the last close of Pair (EUR/USD, written
'   EUR:USD) in the week up to the reporting date.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The last row of the closes from a week before the reporting date to it
        PriceFormula = "=LET(r,STOCKHISTORY(""" & VBA.Replace(Pair, "/", ":") & """," & PRM_ASOF & "-7," & _
            PRM_ASOF & ",0,0,1),INDEX(r,ROWS(r)))"

End Function

Private Function PricesPending() As Boolean

'
'------------------------------------------------------------------------------
'                    TELL WHETHER A PRICE IS STILL AWAITED
'------------------------------------------------------------------------------
' PURPOSE
'   True while a scratch cell is empty or shows an error that is not final,
'   such as #BUSY! while the request runs.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PairIndex               As Long         'Pair
    Dim Value                   As Variant      'What a scratch cell holds

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The first cell still waiting
        For PairIndex = 1 To mPriceCount
            Value = mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_PRICE).Value2
            If VBA.IsError(Value) Then
                If Not IsFinalError(CellErrorNumber(Value)) Then PricesPending = True
            ElseIf VBA.IsEmpty(Value) Then
                PricesPending = True
            End If
            If PricesPending Then Exit Function
        Next PairIndex

End Function

Private Function CellErrorNumber(ByVal Value As Variant) As Long

'
'------------------------------------------------------------------------------
'                       READ THE NUMBER OF A CELL ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   The number of a cell error value ("Error 2042" gives 2042).
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The digits after "Error "
        CellErrorNumber = VBA.CLng(VBA.Val(VBA.Mid$(VBA.CStr(Value), 7)))

End Function

Private Function IsFinalError(ByVal Number As Long) As Boolean

'
'------------------------------------------------------------------------------
'                           TELL A FINAL CELL ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   True for the cell errors a formula ends on, as opposed to the busy
'   state of a request in progress.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The errors of Excel that are an outcome
        Select Case Number
            Case 2000, 2007, 2015, 2023, 2029, 2036, 2042, 2045 To 2050
                IsFinalError = True
            Case Else
        End Select

End Function

Private Function ScratchState(ByVal Value As Variant) As String

'
'------------------------------------------------------------------------------
'                      DESCRIBE WHAT A SCRATCH CELL SHOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Describe what a scratch cell shows, for the message of a lookup
'   without a price.
'
' WHY THIS EXISTS
'   VBA reads a cell error as a number; the message names it as Excel
'   shows it.
'
' INPUTS
'   Value
'     The Value2 of a scratch cell.
'
' RETURNS
'   The error as Excel shows it (#N/A), the busy state of a request, "an
'   empty cell", "text" or "a value that is not a price".
'
' BEHAVIOR
'   Maps the numbers of the cell errors to their texts.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   CellErrorNumber.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The error as Excel shows it, or the kind of value
        If VBA.IsError(Value) Then
            Select Case CellErrorNumber(Value)
                Case 2000
                    ScratchState = "#NULL!"
                Case 2007
                    ScratchState = "#DIV/0!"
                Case 2015
                    ScratchState = "#VALUE!"
                Case 2023
                    ScratchState = "#REF!"
                Case 2029
                    ScratchState = "#NAME?"
                Case 2036
                    ScratchState = "#NUM!"
                Case 2042
                    ScratchState = "#N/A"
                Case 2045
                    ScratchState = "#SPILL!"
                Case 2046
                    ScratchState = "#CONNECT!"
                Case 2047
                    ScratchState = "#BLOCKED!"
                Case 2048
                    ScratchState = "#UNKNOWN!"
                Case 2049
                    ScratchState = "#FIELD!"
                Case 2050
                    ScratchState = "#CALC!"
                Case Else
                    ScratchState = "the busy state of a request (error " & CellErrorNumber(Value) & _
                        "), the data had not come"
            End Select
        ElseIf VBA.IsEmpty(Value) Then
            ScratchState = "an empty cell"
        ElseIf VBA.VarType(Value) = vbString Then
            ScratchState = "text"
        Else
            ScratchState = "a value that is not a price"
        End If

End Function

Private Sub ClearPriceScratch()

'
'------------------------------------------------------------------------------
'                           EMPTY THE SCRATCH COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the scratch cells of every currency row of the running lookup,
'   so that no formula is left in the workbook.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'From the first currency row to the last
        If mPriceHeader Is Nothing Or mPriceLast < 1 Then Exit Sub
        mPriceHeader.Offset(1, FX_COL_PRICE).Resize(mPriceLast, 1).ClearContents

End Sub

'
'------------------------------------------------------------------------------
'
'                                   PRINTING
'
'------------------------------------------------------------------------------
'

Public Sub FitPrintAreas()

'
'------------------------------------------------------------------------------
'           END THE PRINT AREAS AND WRITE THE HEADER OF THE LAST RUN
'------------------------------------------------------------------------------
' PURPOSE
'   End the print area of every worksheet of this workbook at its last
'   filled row, so that the empty rows of a table are not printed, and
'   write the state of the last run in the left header of its pages.
'
' WHY THIS EXISTS
'   The input tables hold thousands of formatted empty rows, and the output
'   tables grow with each run; a fixed print area would print the empty
'   rows or cut the filled ones. A printed page must say which run its
'   figures come from (#402); the footer, the same on every page, is set
'   by the template. ThisWorkbook.Workbook_BeforePrint calls it before
'   every print and print preview.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each worksheet of this workbook: FitPrintArea, then the left
'   header, PrintHeaderText in 8 points with each "&" doubled, written only
'   when it changes. Every worksheet, not only the selected ones: Excel
'   does not tell the handler what it prints, and Print Entire Workbook
'   prints sheets that are not selected. The Cover prints without header
'   (#423). The workbook's Saved flag is kept, so that a print does not ask
'   to save.
'
' ERROR POLICY
'   Best effort: an error leaves the print area and the header as they
'   were and is not reported, so that it never stops the print.
'
' DEPENDENCIES
'   FitPrintArea, PrintHeaderText
'
' NOTES
'   The template sets the print areas from column C, without the
'   navigation bar, and the rows repeated on every page
'   (tools/build_template.py, docs/LAYOUT.md); this moves only their last
'   row. "&8" sets the size of the header text, as the template's footer.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.FitPrintAreas"
    Const HEADER_SIZE           As String = "&8"    'Header text in 8 points

    Dim ErrorNumber             As Long         'The error's number, not reported
    Dim WasSaved                As Boolean      'The Saved flag before the change
    Dim Sheet                   As Worksheet    'A worksheet of this workbook
    Dim Header                  As String       'The left header of every page

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never stop the print
        On Error GoTo ErrorHandler
        WasSaved = ThisWorkbook.Saved
    'The header of the last run, with "&" doubled as a header needs
        Header = HEADER_SIZE & VBA.Replace$(PrintHeaderText(), "&", "&&")

'------------------------------------------------------------------------------
' FIT EACH SHEET
'------------------------------------------------------------------------------
    'Every worksheet of this workbook, whichever of them Excel prints; the
    'header is written only when it changes, a slow page setting
        For Each Sheet In ThisWorkbook.Worksheets
            FitPrintArea Sheet
            If Sheet.Name <> SH_COVER And Sheet.PageSetup.LeftHeader <> Header Then
                Sheet.PageSetup.LeftHeader = Header
            End If
        Next Sheet

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Keep the Saved flag, then exit before the error handler
        ThisWorkbook.Saved = WasSaved
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, which never stops the print
        ErrorNumber = Err.Number
        Debug.Print PROC_NAME & ": error " & ErrorNumber & " left the print area as it was"
    'Leave the print as Excel has it
        On Error Resume Next
        ThisWorkbook.Saved = WasSaved
        On Error GoTo 0

End Sub

Public Function PrintHeaderText() As String

'
'------------------------------------------------------------------------------
'                    DESCRIBE THE LAST RUN FOR A PRINTED PAGE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the text of the header of a printed page: the reporting date,
'   the class and the time of the last completed run, or why there are no
'   results.
'
' WHY THIS EXISTS
'   A printout must say which run its figures come from (#402).
'   FitPrintAreas writes it in the left header of every page; the
'   workbook scenarios read it after a run.
'
' INPUTS
'   None
'
' RETURNS
'   From the run summary (NM_RUNINFO), which CORE_Engine.WriteRunInfo and
'   ClearAllOutputs write:
'     - a completed run: "Reporting date yyyy-mm-dd | REGULATORY | Run
'       yyyy-mm-dd hh:mm:ss", WHAT-IF in place of REGULATORY when the
'       parameters differ from the reference set;
'     - a stopped run: "Run yyyy-mm-dd hh:mm:ss stopped: no results";
'     - a validation stopped by input errors: "Validation yyyy-mm-dd
'       hh:mm:ss stopped: no results";
'     - a validation: "Inputs validated yyyy-mm-dd hh:mm:ss: no results";
'     - cleared outputs: "Outputs cleared yyyy-mm-dd hh:mm:ss: no results";
'     - anything else, the template's text included: "No run yet: no
'       results".
'
' BEHAVIOR
'   Reads the summary line and takes from it the time stamp after its
'   first words, the date after " | reporting date " and the class from
'   " | regulatory parameters" or " | WHAT-IF". A part it cannot find is
'   left out.
'
' ERROR POLICY
'   Never raises: an unreadable summary gives "No run yet: no results".
'
' DEPENDENCIES
'   M_Sheets.NamedCell; CORE_Config.NM_RUNINFO.
'
' NOTES
'   The words it looks for are those of CORE_Engine.WriteRunInfo and
'   ClearAllOutputs; a change there changes the header.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.PrintHeaderText"
    Const RUN_WORDS             As String = "Last run "             'A run, completed or stopped
    Const CHECK_WORDS           As String = "Last validation "      'A validation of the inputs
    Const CLEAR_WORDS           As String = "Outputs cleared "      'Cleared outputs
    Const DATE_WORDS            As String = " | reporting date "    'Before the reporting date
    Const STAMP_LENGTH          As Long = 19                        'yyyy-mm-dd hh:mm:ss
    Const DATE_LENGTH           As Long = 10                        'yyyy-mm-dd
    Const NO_RUN                As String = "No run yet: no results"

    Dim Cell                    As Range        'The run summary cell
    Dim Summary                 As String       'The run summary line
    Dim Stamp                   As String       'The time of the run
    Dim Position                As Long         'Where the reporting date starts
    Dim Text                    As String       'The header text

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never raise: the header is not worth stopping a print
        On Error GoTo ErrorHandler
        Text = NO_RUN

'------------------------------------------------------------------------------
' READ THE SUMMARY
'------------------------------------------------------------------------------
    'The summary line, empty without the cell
        Set Cell = M_Sheets.NamedCell(NM_RUNINFO)
        If Not Cell Is Nothing Then Summary = CORE_Util.SafeStr(Cell.Value2)

'------------------------------------------------------------------------------
' DESCRIBE THE RUN
'------------------------------------------------------------------------------
    'A run: stopped, or completed with its reporting date and class
        If VBA.Left$(Summary, VBA.Len(RUN_WORDS)) = RUN_WORDS Then
            Stamp = VBA.Trim$(VBA.Mid$(Summary, VBA.Len(RUN_WORDS) + 1, STAMP_LENGTH))
            If VBA.InStr(1, Summary, " FAILED", vbBinaryCompare) > 0 Then
                Text = "Run " & Stamp & " stopped: no results"
            Else
                Text = "Run " & Stamp
                If VBA.InStr(1, Summary, " | WHAT-IF", vbBinaryCompare) > 0 Then
                    Text = "WHAT-IF | " & Text
                ElseIf VBA.InStr(1, Summary, " | regulatory parameters", vbBinaryCompare) > 0 Then
                    Text = "REGULATORY | " & Text
                End If
                Position = VBA.InStr(1, Summary, DATE_WORDS, vbBinaryCompare)
                If Position > 0 Then
                    Text = "Reporting date " & VBA.Mid$(Summary, Position + VBA.Len(DATE_WORDS), DATE_LENGTH) & _
                        " | " & Text
                End If
            End If
    'A validation, stopped or not, or cleared outputs: no results
        ElseIf VBA.Left$(Summary, VBA.Len(CHECK_WORDS)) = CHECK_WORDS Then
            Stamp = VBA.Trim$(VBA.Mid$(Summary, VBA.Len(CHECK_WORDS) + 1, STAMP_LENGTH))
            If VBA.InStr(1, Summary, " STOPPED", vbBinaryCompare) > 0 Then
                Text = "Validation " & Stamp & " stopped: no results"
            Else
                Text = "Inputs validated " & Stamp & ": no results"
            End If
        ElseIf VBA.Left$(Summary, VBA.Len(CLEAR_WORDS)) = CLEAR_WORDS Then
            Text = "Outputs cleared " & VBA.Trim$(VBA.Mid$(Summary, VBA.Len(CLEAR_WORDS) + 1, STAMP_LENGTH)) & _
                ": no results"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the cell, return the text, then exit before the error handler
        Set Cell = Nothing
        PrintHeaderText = Text
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'An unreadable summary: no run to describe
        Debug.Print PROC_NAME & ": error " & Err.Number & ", the header says no run"
        PrintHeaderText = NO_RUN

End Function

Private Sub FitPrintArea(ByVal Sheet As Worksheet)

'
'------------------------------------------------------------------------------
'                  END ONE PRINT AREA AT ITS LAST FILLED ROW
'------------------------------------------------------------------------------
' PURPOSE
'   End the print area of a sheet that prints on several pages at the last
'   row with a value in its columns, the bottom of its last picture, or its
'   repeated rows.
'
' WHY THIS EXISTS
'   FitPrintAreas fits each sheet the same way.
'
' INPUTS
'   Sheet
'     The worksheet whose print area is fitted.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A sheet without a print area, or one that prints on one page, is left
'   alone. The rows searched run to the last row of the used range, so that
'   an area ended earlier grows again with the table. A picture, such as
'   the calculation reference of README, is printed whole. The area is
'   written only when it changes.
'
' ERROR POLICY
'   Excel's errors are raised to FitPrintAreas.
'
' DEPENDENCIES
'   Excel object model: PageSetup, Range.Find, Shapes.
'
' NOTES
'   The type of a picture is written as a number (MSO_PICTURE), so that the
'   module needs no Office constant.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.FitPrintArea"
    Const MSO_PICTURE           As Long = 13    'Shape type of a picture (msoPicture)

    Dim Area                    As Range        'The print area as it stands
    Dim Searched                As Range        'Its columns, down to the used range
    Dim Found                   As Range        'The last cell with a value
    Dim LastRow                 As Long         'The last row to print
    Dim TitleRows               As String       'The rows repeated on every page
    Dim Picture                 As Object       'A shape of the sheet
    Dim Fitted                  As String       'The address of the fitted area

'------------------------------------------------------------------------------
' VALIDATE THE SHEET
'------------------------------------------------------------------------------
    'Leave a sheet without a print area, or printed on one page
        If VBA.Len(Sheet.PageSetup.PrintArea) = 0 Then Exit Sub
        If VBA.VarType(Sheet.PageSetup.FitToPagesTall) <> vbBoolean Then Exit Sub

'------------------------------------------------------------------------------
' FIND THE LAST FILLED ROW
'------------------------------------------------------------------------------
    'The columns of the area, down to the last row of the used range
        Set Area = Sheet.Range(Sheet.PageSetup.PrintArea)
        LastRow = Sheet.UsedRange.Row + Sheet.UsedRange.Rows.Count - 1
        If LastRow < Area.Row Then LastRow = Area.Row
        Set Searched = Sheet.Range(Area.Cells(1, 1), Sheet.Cells(LastRow, Area.Column + Area.Columns.Count - 1))
    'The last cell that shows a value, empty formulas and formatting aside
        Set Found = Searched.Find(What:="*", After:=Searched.Cells(1, 1), LookIn:=xlValues, _
            LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
        LastRow = Area.Row
        If Not Found Is Nothing Then LastRow = Found.Row
    'Down to the bottom of every picture, which holds no value
        For Each Picture In Sheet.Shapes
            If Picture.Type = MSO_PICTURE Then
                If Picture.BottomRightCell.Row > LastRow Then LastRow = Picture.BottomRightCell.Row
            End If
        Next Picture
    'Never above the rows repeated on every page
        TitleRows = Sheet.PageSetup.PrintTitleRows
        If VBA.Len(TitleRows) > 0 Then
            If Sheet.Range(TitleRows).Row + Sheet.Range(TitleRows).Rows.Count - 1 > LastRow Then
                LastRow = Sheet.Range(TitleRows).Row + Sheet.Range(TitleRows).Rows.Count - 1
            End If
        End If

'------------------------------------------------------------------------------
' SET THE PRINT AREA
'------------------------------------------------------------------------------
    'The same columns, down to that row, written only when it changes
        Fitted = Sheet.Range(Area.Cells(1, 1), Sheet.Cells(LastRow, Area.Column + Area.Columns.Count - 1)).Address
        If Fitted <> Area.Address Then Sheet.PageSetup.PrintArea = Fitted

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the ranges and the shape
        Set Picture = Nothing
        Set Found = Nothing
        Set Searched = Nothing
        Set Area = Nothing

End Sub

'
'------------------------------------------------------------------------------
'
'                                  OPEN MACRO
'
'------------------------------------------------------------------------------
'

Public Sub Auto_Open()

'
'------------------------------------------------------------------------------
'                        PROTECT THE SHEETS ON OPENING
'------------------------------------------------------------------------------
' PURPOSE
'   Run by Excel when the user opens the workbook: protects every sheet
'   again for the user interface only (ProtectSheets), then shows the Cover
'   without its macro notice (OpenOnCover).
'
' WHY THIS EXISTS
'   Excel saves neither UserInterfaceOnly nor EnableOutlining with the
'   file, so the protection has to be applied again on opening. The notice
'   says that macros are disabled, so it is hidden as soon as they run.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ProtectSheets, then OpenOnCover.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   ProtectSheets, OpenOnCover
'
' NOTES
'   Excel runs the macro by this name; it must not be renamed.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
    'Protect every sheet for the user interface only
        ProtectSheets

'------------------------------------------------------------------------------
' SHOW THE COVER
'------------------------------------------------------------------------------
    'Open on the Cover, without the notice that macros are disabled
        OpenOnCover

End Sub

Public Sub OpenOnCover()

'
'------------------------------------------------------------------------------
'                   SHOW THE COVER WITHOUT ITS MACRO NOTICE
'------------------------------------------------------------------------------
' PURPOSE
'   Activate the Cover and hide the row of its macro notice, keeping the
'   workbook's Saved flag.
'
' WHY THIS EXISTS
'   The workbook opens on the Cover even when it was saved on another
'   sheet, and the notice that macros are disabled is wrong once they run;
'   the saved file shows it again (CoverNoticeBeforeSave), for a reader
'   without macros (#423).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when this workbook is not the active one, has no
'     window, or has no Cover
'   - Turns events and screen updating off, activates the Cover, hides the
'     notice, then restores events, screen updating and the Saved flag
'
' ERROR POLICY
'   Never raises: the Cover stays as it is when it cannot be shown.
'
' DEPENDENCIES
'   Auto_Open, ShowCoverNotice, M_Sheets.GetSheet, CORE_Config (SH_COVER)
'
' NOTES
'   Public so that a test can call it.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WasSaved                As Boolean      'The workbook's Saved flag before
    Dim SavedEvents             As Boolean      'Application.EnableEvents before
    Dim SavedScreen             As Boolean      'Application.ScreenUpdating before
    Dim Cover                   As Worksheet    'The Cover

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never raise: the Cover stays as it is when it cannot be shown
        On Error GoTo Failed
    'Skip a workbook that is not the one in front, or has no window
        If Not Application.ActiveWorkbook Is ThisWorkbook Then Exit Sub
        If ThisWorkbook.Windows.Count = 0 Then Exit Sub
    'Skip a workbook without a Cover
        Set Cover = GetSheet(SH_COVER)

'------------------------------------------------------------------------------
' SHOW THE COVER
'------------------------------------------------------------------------------
    'Keep the Saved flag, events and screen updating
        WasSaved = ThisWorkbook.Saved
        SavedEvents = Application.EnableEvents
        SavedScreen = Application.ScreenUpdating
        Application.EnableEvents = False
        Application.ScreenUpdating = False
    'Show the Cover without the notice
        Cover.Activate
        ShowCoverNotice False
    'Restore what was changed
        Application.ScreenUpdating = SavedScreen
        Application.EnableEvents = SavedEvents
        ThisWorkbook.Saved = WasSaved
        Set Cover = Nothing

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error label
        Exit Sub

Failed:
    'Restore events and screen updating when they were changed
        On Error Resume Next
        If Not Cover Is Nothing Then
            Application.ScreenUpdating = SavedScreen
            Application.EnableEvents = SavedEvents
            ThisWorkbook.Saved = WasSaved
        End If
        Set Cover = Nothing
        On Error GoTo 0

End Sub

Public Function CoverNoticeShown() As Boolean

'
'------------------------------------------------------------------------------
'                     TELL WHETHER THE MACRO NOTICE SHOWS
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the row of the Cover's macro notice is visible.
'
' WHY THIS EXISTS
'   The save shows the notice only when it is hidden, and the tests read
'   its state (#423).
'
' INPUTS
'   None
'
' RETURNS
'   True when the row of the workbook name NM_COVER_NOTICE is visible, or
'   cannot be read; False when it is hidden.
'
' BEHAVIOR
'   Reads the Hidden property of the row of the notice.
'
' ERROR POLICY
'   Never raises: True when the row cannot be read.
'
' DEPENDENCIES
'   CORE_Config (NM_COVER_NOTICE)
'
' NOTES
'   None
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ THE ROW
'------------------------------------------------------------------------------
    'Read the row of the notice; True when it cannot be read
        On Error GoTo Failed
        CoverNoticeShown = Not ThisWorkbook.Names(NM_COVER_NOTICE).RefersToRange.EntireRow.Hidden

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error label
        Exit Function

Failed:
    'A notice that cannot be read counts as shown
        CoverNoticeShown = True

End Function

Public Sub CoverNoticeBeforeSave()

'
'------------------------------------------------------------------------------
'                  SAVE THE MACRO NOTICE SHOWN FOR THE READER
'------------------------------------------------------------------------------
' PURPOSE
'   Before a save, show the Cover's macro notice when it is hidden, and
'   schedule its hiding again for a save that never ends.
'
' WHY THIS EXISTS
'   A file saved with the notice hidden would open without it when macros
'   are disabled, the one case it is for (#423).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Notes whether the notice is hidden
'   - When it is, shows it and schedules CoverNoticeAfterSave with
'     Application.OnTime, which runs once Excel is idle again, for a save
'     that ends without Workbook_AfterSave, such as a cancelled Save As
'
' ERROR POLICY
'   Never raises: a failure leaves the notice as it is.
'
' DEPENDENCIES
'   ThisWorkbook.Workbook_BeforeSave, CoverNoticeShown, ShowCoverNotice,
'   NoticeRestoreProcedure
'
' NOTES
'   None
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SHOW THE NOTICE
'------------------------------------------------------------------------------
    'Show a hidden notice and schedule the restore
        On Error GoTo Failed
        mNoticeHiddenForSave = Not CoverNoticeShown()
        If mNoticeHiddenForSave Then
            ShowCoverNotice True
            mNoticeRestoreAt = Now
            mNoticeRestoreName = NoticeRestoreProcedure()
            Application.OnTime mNoticeRestoreAt, mNoticeRestoreName
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error label
        Exit Sub

Failed:
    'Leave the notice as it is
        Err.Clear

End Sub

Public Sub CoverNoticeAfterSave()

'
'------------------------------------------------------------------------------
'                   HIDE THE MACRO NOTICE AGAIN AFTER A SAVE
'------------------------------------------------------------------------------
' PURPOSE
'   After a save, hide the Cover's macro notice again when
'   CoverNoticeBeforeSave showed it, and cancel the restore it scheduled.
'
' WHY THIS EXISTS
'   Macros are running, so the notice must not stay on screen after the
'   save (#423).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Cancels the scheduled restore
'   - Hides the notice when it was shown for the save, keeping the Saved
'     flag, so that the workbook stays saved
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   ThisWorkbook.Workbook_AfterSave, Application.OnTime,
'   CancelNoticeRestore, ShowCoverNotice
'
' NOTES
'   Also run by the restore that CoverNoticeBeforeSave schedules.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' HIDE THE NOTICE
'------------------------------------------------------------------------------
    'Cancel the restore, then hide the notice it was shown for
        CancelNoticeRestore
        On Error GoTo Failed
        If mNoticeHiddenForSave Then ShowCoverNotice False

Failed:
    'Forget the save in every case
        mNoticeHiddenForSave = False
        Err.Clear

End Sub

Private Sub ShowCoverNotice( _
    ByVal Shown As Boolean)

'
'------------------------------------------------------------------------------
'                        SHOW OR HIDE THE MACRO NOTICE
'------------------------------------------------------------------------------
' PURPOSE
'   Show or hide the row of the Cover's macro notice, keeping the
'   workbook's Saved flag.
'
' ERROR POLICY
'   Never raises: a failure leaves the row as it is.
'
' DEPENDENCIES
'   ProtectSheet, which lets the macros change the protected Cover
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WasSaved                As Boolean      'The workbook's Saved flag before
    Dim Notice                  As Range        'The cell of the notice

'------------------------------------------------------------------------------
' CHANGE THE ROW
'------------------------------------------------------------------------------
    'Protect for the user interface only, change the row, keep the Saved flag
        WasSaved = ThisWorkbook.Saved
        On Error GoTo Done
        Set Notice = ThisWorkbook.Names(NM_COVER_NOTICE).RefersToRange
        ProtectSheet Notice.Worksheet
        Notice.EntireRow.Hidden = Not Shown

Done:
    'Restore the Saved flag and release the cell
        ThisWorkbook.Saved = WasSaved
        Set Notice = Nothing

End Sub

Private Function NoticeRestoreProcedure() As String

'
'------------------------------------------------------------------------------
'                  NAME THE RESTORE OF THE NOTICE FOR ONTIME
'------------------------------------------------------------------------------
' PURPOSE
'   The procedure Application.OnTime runs to hide the notice again: this
'   workbook's CoverNoticeAfterSave, the workbook name quoted.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' NAME THE PROCEDURE
'------------------------------------------------------------------------------
    'Quote the workbook name as Excel requires
        NoticeRestoreProcedure = "'" & VBA.Replace$(ThisWorkbook.Name, "'", "''") & _
            "'!M_Main.CoverNoticeAfterSave"

End Function

Private Sub CancelNoticeRestore()

'
'------------------------------------------------------------------------------
'                         CANCEL THE SCHEDULED RESTORE
'------------------------------------------------------------------------------
' PURPOSE
'   Cancel the restore of the notice that CoverNoticeBeforeSave scheduled,
'   if any, then forget it.
'
' ERROR POLICY
'   Never raises: a restore that already ran cannot be cancelled.
'
' UPDATED
'   2026-12-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'Cancel a pending restore, then forget it
        On Error GoTo Done
        If mNoticeRestoreAt <> 0 Then
            Application.OnTime mNoticeRestoreAt, mNoticeRestoreName, , False
        End If

Done:
    'Forget the restore in every case
        mNoticeRestoreAt = 0
        mNoticeRestoreName = VBA.vbNullString
        Err.Clear

End Sub

Private Sub ProtectSheets()

'
'------------------------------------------------------------------------------
'                             PROTECT EVERY SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Protect every sheet again, without a password and for the user
'   interface only, so that the macros can write the output sheets while
'   the user can change only the unlocked input cells. The input sheets
'   keep filtering, sorting and inserting rows, as in the template; the
'   README sheet keeps its row groups. Excel saves neither
'   UserInterfaceOnly nor EnableOutlining with the file, so this runs when
'   the workbook opens and before each operation.
'
' ERROR POLICY
'   Never raises: a sheet protected with a password stays as it is.
'
' DEPENDENCIES
'   ProtectSheet
'
' UPDATED
'   2026-10-29
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet                   As Worksheet    'Each worksheet

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
    'Protect each worksheet of this workbook in turn
        For Each Sheet In ThisWorkbook.Worksheets
            ProtectSheet Sheet
        Next Sheet

End Sub

Private Sub ProtectSheet(ByVal Sheet As Worksheet)

'
'------------------------------------------------------------------------------
'                              PROTECT ONE SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Protect one sheet for the user interface only, with the options the
'   template gives it (tools/build_template.py).
'
' ERROR POLICY
'   Never raises: a sheet protected with a password stays as it is.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Leave the sheet as it is when it cannot be protected
        On Error GoTo Failed

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
    'Keep sorting, filtering and inserting rows on the input sheets, and
    'filtering on the sheets with a filter on their header (Checks: #373)
        Select Case Sheet.Name
            Case SH_PARAMS, SH_NS, SH_TX, SH_BANKNS, SH_BANKTX
                Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                    UserInterfaceOnly:=True, AllowSorting:=True, AllowFiltering:=True, _
                    AllowInsertingRows:=True
            Case SH_RECON, SH_TXRECON, SH_CHECKS
                Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                    UserInterfaceOnly:=True, AllowFiltering:=True
            Case Else
                Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                    UserInterfaceOnly:=True
        End Select
    'Let the row groups of the README sheet expand and collapse
        If Sheet.Name = SH_README Then
            Sheet.EnableOutlining = True
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Ignore the failure: a sheet protected with a password stays as it is

End Sub

'
'------------------------------------------------------------------------------
'
'                               OPERATION RUNNER
'
'------------------------------------------------------------------------------
'

Private Function ExecuteOperation(ByVal Operation As Long) As String

'
'------------------------------------------------------------------------------
'                              RUN ONE OPERATION
'------------------------------------------------------------------------------
' PURPOSE
'   Protect every sheet for the user interface only, run one operation
'   with Excel prepared for speed, restore Excel, then report the outcome.
'
' WHY THIS EXISTS
'   The three button macros and RunSFT_Silent share one path that prepares
'   and restores Excel and reports the outcome.
'
' INPUTS
'   Operation
'     OP_RUN, OP_VALIDATE or OP_CLEAR.
'
' RETURNS
'   The result line built by ReportOutcome; empty when the operation raised
'   an error or was refused because another was running (in silent mode
'   these are raised instead).
'
' BEHAVIOR
'   In order:
'     - refuses to start while another operation is running
'     - protects every sheet for the user interface only
'     - captures calculation mode, events and screen updating, then turns
'       off screen updating and events and sets manual calculation
'     - unless clearing, recalculates and stops with ERR_RECALC_PENDING
'       when Excel has not finished
'     - empties the reconciliation sheets
'     - runs the operation; a run is followed by the reconciliation with
'       the bank sheets (M_Reconcile)
'     - when the captured mode was manual, recalculates ReconSummary, the
'       Dashboard and Home, which Excel would otherwise leave stale
'     - restores the captured settings and reports the outcome or the
'       error
'
' ERROR POLICY
'   The primary error is copied into locals before cleanup and reported, or
'   raised in silent mode, after cleanup. A cleanup failure is reported
'   with it, or on its own when the operation succeeded.
'
' DEPENDENCIES
'   ProtectSheets, M_Engine.Calculate, M_Reconcile.ClearReconciliations,
'   M_Reconcile.ReconcileAfterRun, ClearAllOutputs, RefreshSummaries,
'   RestoreSettings, ReportOutcome, ReportFailure
'
' NOTES
'   The error handler resumes at CleanUp, so the restoration and the report
'   run on every path.
'
' STATE OWNERSHIP
'   Captures calculation mode, events and screen updating before changing
'   them, and restores the captured values on every path.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ExecuteOperation"

    Dim SavedCalculation        As XlCalculation    'Calculation mode before the operation
    Dim SavedEvents             As Boolean          'EnableEvents before the operation
    Dim SavedScreen             As Boolean          'ScreenUpdating before the operation
    Dim StateCaptured           As Boolean          'True once all three were read
    Dim Completed               As Boolean          'True when the operation completed
    Dim ErrorNumber             As Long             'Primary error number; 0 for none
    Dim ErrorSource             As String           'Primary error source
    Dim ErrorDescription        As String           'Primary error description
    Dim CleanupDetails          As String           'Restoration failures; empty when all restored

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Refuse a second operation while one is in progress
        If mRunning Then
            ReportFailure ERR_RUN_ACTIVE, "M_Main.ExecuteOperation", _
                "An SFT operation is already running.", vbNullString
            Exit Function
        End If
    'Mark the operation as running
        mRunning = True
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' PROTECT FOR THE USER INTERFACE ONLY
'------------------------------------------------------------------------------
    'The protection Excel restores on opening blocks the macros as well;
    'protected again for the user interface only, the sheets can be written
        ProtectSheets

'------------------------------------------------------------------------------
' CAPTURE AND PREPARE EXCEL
'------------------------------------------------------------------------------
    'Capture the settings the operation changes
        SavedCalculation = Application.Calculation
        SavedEvents = Application.EnableEvents
        SavedScreen = Application.ScreenUpdating
        StateCaptured = True
    'Prepare Excel for speed
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual

'------------------------------------------------------------------------------
' BRING FORMULA INPUTS UP TO DATE
'------------------------------------------------------------------------------
    'In manual calculation a formula input could still hold an old result;
    'Calculate brings every dirty cell up to date before the engine reads
        If Operation <> OP_CLEAR Then
            Application.Calculate
            If Application.CalculationState <> xlDone Then
                Err.Raise ERR_RECALC_PENDING, "M_Main.ExecuteOperation", _
                    "Excel did not finish recalculating the inputs, so the operation was not started."
            End If
        End If

'------------------------------------------------------------------------------
' RUN THE OPERATION
'------------------------------------------------------------------------------
    'Empty the reconciliation sheets first: a reconciliation never outlives
    'the run it compared, even when this operation fails
        mReconMessage = vbNullString
        M_Reconcile.ClearReconciliations "No reconciliation: the operation started " & _
            Format$(Now, "yyyy-mm-dd hh:mm:ss") & " did not complete a run."
    'Calculate and reconcile, validate or clear
        Select Case Operation
            Case OP_RUN
                Completed = M_Engine.Calculate(True)
                mReconMessage = M_Reconcile.ReconcileAfterRun(Completed)
            Case OP_VALIDATE
                Completed = M_Engine.Calculate(False)
                M_Reconcile.ClearReconciliations "No reconciliation: Validate inputs cleared the outputs " & _
                    Format$(Now, "yyyy-mm-dd hh:mm:ss") & "."
            Case OP_CLEAR
                ClearAllOutputs
                Completed = True
            Case Else
                'Any other value runs nothing and leaves Completed False
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
CleanUp:
    'Restore normal error handling
        On Error GoTo 0
    'Restore Excel when its settings were captured; in manual calculation mode
    'the formula-only summaries are brought up to date first, or they would
    'go on showing the outputs this operation replaced
        If StateCaptured Then
            If SavedCalculation = xlCalculationManual Then
                RefreshSummaries
            End If
            CleanupDetails = RestoreSettings(SavedCalculation, SavedEvents, SavedScreen)
        End If
    'Allow the next operation
        mRunning = False
    'Report the error, or the outcome and its result line
        If ErrorNumber <> 0 Then
            ReportFailure ErrorNumber, ErrorSource, ErrorDescription, CleanupDetails
        Else
            ExecuteOperation = ReportOutcome(Operation, Completed, CleanupDetails)
        End If
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Capture the primary error
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Restore Excel and report through the clean exit
        Resume CleanUp

End Function

Private Sub ClearAllOutputs()

'
'------------------------------------------------------------------------------
'                           CLEAR ALL OUTPUT TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the Results, Positions, LegCalc and Checks tables and the two
'   reconciliation sheets, and write the time of clearing as the run
'   summary.
'
' ERROR POLICY
'   Raises ERR_OUTPUT_LAYOUT through OutputFirstRow when a table cannot be
'   located. Without the run-summary name the summary is not written.
'
' DEPENDENCIES
'   M_Sheets: ClearOutputBlock, GetSheet, OutputFirstRow, NamedCell,
'   ShowAllRows, ClearRunInputs; M_Reconcile.ClearReconciliations
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Info                    As Range        'Run summary cell, named NM_RUNINFO

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Empty the four output tables
        ClearOutputBlock GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), RS_NCOLS
        ClearOutputBlock GetSheet(SH_POSITIONS), OutputFirstRow(SH_POSITIONS), PS_NCOLS
        ClearOutputBlock GetSheet(SH_LEGCALC), OutputFirstRow(SH_LEGCALC), LC_NCOLS
        ClearOutputBlock GetSheet(SH_CHECKS), OutputFirstRow(SH_CHECKS), CK_NCOLS
    'Show the rows a filter on Checks hides, so that the next lines are seen
    '(#373)
        ShowAllRows GetSheet(SH_CHECKS)
    'Empty the two reconciliation sheets
        M_Reconcile.ClearReconciliations "Outputs cleared " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & "."
    'Forget the inputs of the last run, so that the status line of Results
    'shows nothing (#373)
        ClearRunInputs

'------------------------------------------------------------------------------
' WRITE RUN SUMMARY
'------------------------------------------------------------------------------
    'Record the time of clearing when the run-summary cell exists
        Set Info = NamedCell(NM_RUNINFO)
        If Not Info Is Nothing Then
            Info.Value = "Outputs cleared " & Format$(Now, "yyyy-mm-dd hh:mm:ss")
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                               RESTORE SETTINGS
'
'------------------------------------------------------------------------------
'

Private Sub RefreshSummaries()
'
'------------------------------------------------------------------------------
'                    RECALCULATE THE FORMULA-ONLY SUMMARIES
'------------------------------------------------------------------------------
' PURPOSE
'   Recalculate the status line of Results, then ReconSummary, the
'   Dashboard and Home, in that order.
'
' WHY THIS EXISTS
'   In manual calculation mode Excel does not recalculate them when an
'   operation rewrites the outputs they read, and restoring the mode does
'   not either; they would show the state and figures of the run before.
'   The status line compares the inputs with the copy a run keeps (#373);
'   its sheet is recalculated, so that the counts of changed cells it adds
'   are brought up to date before it.
'
' ERROR POLICY
'   Best effort: a missing sheet or name or a failed recalculation is
'   skipped, so that it never hides the outcome of the operation.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetName               As Variant      'Each summary sheet

'------------------------------------------------------------------------------
' RECALCULATE
'------------------------------------------------------------------------------
    'Skip what cannot be recalculated
        On Error Resume Next
    'The status line of Results and the counts it adds
        ThisWorkbook.Names(NM_RESULTS_STATUS).RefersToRange.Worksheet.Calculate
        Err.Clear
    'Each sheet after the sheets it reads
        For Each SheetName In VBA.Split(SH_SUMMARIES, ",")
            ThisWorkbook.Worksheets(VBA.CStr(SheetName)).Calculate
        Next SheetName
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Function RestoreSettings( _
    ByVal SavedCalculation As XlCalculation, _
    ByVal SavedEvents As Boolean, _
    ByVal SavedScreen As Boolean) As String
'
'------------------------------------------------------------------------------
'                        RESTORE THE CAPTURED SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Restore the three captured settings, each attempted on its own.
'
' RETURNS
'   The failures as text; empty when all three were restored.
'
' DEPENDENCIES
'   RestoreCalculation, RestoreEvents, RestoreScreenUpdating, AppendDetail
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Restore each setting and join the failures
        RestoreSettings = AppendDetail(AppendDetail(RestoreCalculation(SavedCalculation), _
            RestoreEvents(SavedEvents)), RestoreScreenUpdating(SavedScreen))

End Function

Private Function RestoreCalculation(ByVal SavedCalculation As XlCalculation) As String

'
'------------------------------------------------------------------------------
'                         RESTORE THE CALCULATION MODE
'------------------------------------------------------------------------------
' PURPOSE
'   Put the calculation mode back.
'
' RETURNS
'   "" on success; the failure as text otherwise.
'
' ERROR POLICY
'   Contains its own error.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn a failure into the returned text
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Put the captured calculation mode back
        Application.Calculation = SavedCalculation

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return the failure as text
        RestoreCalculation = "calculation mode not restored (error " & Err.Number & ": " & _
            Err.Description & ")"

End Function

Private Function RestoreEvents(ByVal SavedEvents As Boolean) As String

'
'------------------------------------------------------------------------------
'                                RESTORE EVENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Put EnableEvents back.
'
' RETURNS
'   "" on success; the failure as text otherwise.
'
' ERROR POLICY
'   Contains its own error.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn a failure into the returned text
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Put the captured EnableEvents value back
        Application.EnableEvents = SavedEvents

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return the failure as text
        RestoreEvents = "events not restored (error " & Err.Number & ": " & Err.Description & ")"

End Function

Private Function RestoreScreenUpdating(ByVal SavedScreen As Boolean) As String

'
'------------------------------------------------------------------------------
'                           RESTORE SCREEN UPDATING
'------------------------------------------------------------------------------
' PURPOSE
'   Put ScreenUpdating back.
'
' RETURNS
'   "" on success; the failure as text otherwise.
'
' ERROR POLICY
'   Contains its own error.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn a failure into the returned text
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Put the captured ScreenUpdating value back
        Application.ScreenUpdating = SavedScreen

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return the failure as text
        RestoreScreenUpdating = "screen updating not restored (error " & Err.Number & ": " & _
            Err.Description & ")"

End Function

Private Function AppendDetail(ByVal Existing As String, ByVal Addition As String) As String

'
'------------------------------------------------------------------------------
'                            JOIN TWO FAILURE TEXTS
'------------------------------------------------------------------------------
' PURPOSE
'   Join two failure texts with "; ", skipping empty ones.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' JOIN
'------------------------------------------------------------------------------
    'Return the other text when one is empty, otherwise both joined
        If VBA.Len(Existing) = 0 Then
            AppendDetail = Addition
        ElseIf VBA.Len(Addition) = 0 Then
            AppendDetail = Existing
        Else
            AppendDetail = Existing & "; " & Addition
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                                  REPORTING
'
'------------------------------------------------------------------------------
'

Private Function ReportOutcome( _
    ByVal Operation As Long, _
    ByVal Completed As Boolean, _
    ByVal CleanupDetails As String) As String
'
'------------------------------------------------------------------------------
'                              REPORT THE OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Tell the user how the operation ended, and build the result line of
'   RunSFT_Silent. A completed run's message says that the risk weight,
'   RWA and own funds are illustrative (D7; the support matrix, #248).
'   A run stopped before its parameters were checked has no run class,
'   and the message leaves it out (#220).
'
' WHY THIS EXISTS
'   The message for the user and the result line for automation are built
'   from the same counters in one place.
'
' INPUTS
'   Operation
'     OP_RUN, OP_VALIDATE or OP_CLEAR.
'
'   Completed
'     True when the operation completed; False when the run stopped.
'
'   CleanupDetails
'     Restoration failures; empty when all settings were restored.
'
' RETURNS
'   "OK" or "STOPPED", the run class, the error and warning counts and the
'   totals per regime, separated by " | "; "OK | cleared" for OP_CLEAR.
'
' BEHAVIOR
'   Composes the message and the result line from the CORE_Engine totals,
'   run class and error and warning counts, adds what the reconciliation
'   says to the message only, then raises or appends a cleanup failure and
'   shows the message through Notify.
'
' ERROR POLICY
'   A cleanup failure is raised in silent mode as ERR_CLEANUP_FAILED, or
'   shown with the outcome otherwise.
'
' DEPENDENCIES
'   CORE_Engine: TotalsText, RunClass, ErrorCount, WarningCount;
'   AppendDetail, Notify
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ReportOutcome"

    Dim Message                 As String       'Text for the user
    Dim Totals                  As String       'Totals per regime

'------------------------------------------------------------------------------
' COMPOSE
'------------------------------------------------------------------------------
    'Build the message and the result line for the operation and its outcome
        Select Case Operation
            Case OP_CLEAR
                Message = "Outputs cleared."
                ReportOutcome = "OK | cleared"
            Case Else
                Totals = AppendDetail(CORE_Engine.TotalsText(RG_CRR), _
                    CORE_Engine.TotalsText(RG_BCBS))
                If Completed Then
                    ReportOutcome = "OK"
                    If Operation = OP_RUN Then
                        Message = "SFT run completed." & vbLf & vbLf & _
                            Replace(Totals, "; ", vbLf) & vbLf & _
                            "The risk weight, RWA and own funds are illustrative: only E* is supported."
                    Else
                        Message = "Validation completed: outputs cleared."
                    End If
                Else
                    ReportOutcome = "STOPPED"
                    Message = "The run stopped: see the Checks sheet."
                End If
                ReportOutcome = ReportOutcome & " | " & CORE_Engine.RunClass & " | errors " & _
                    CORE_Engine.ErrorCount & " | warnings " & CORE_Engine.WarningCount & _
                    " | FX " & M_Engine.FxSourceText()
                If VBA.Len(Totals) > 0 Then
                    ReportOutcome = ReportOutcome & " | " & Totals
                End If
                Message = Message & vbLf & vbLf & "Errors " & CORE_Engine.ErrorCount & _
                    ", warnings " & CORE_Engine.WarningCount & " (see Checks)."
                If VBA.Len(CORE_Engine.RunClass) > 0 Then
                    Message = Message & " Run class: " & CORE_Engine.RunClass & "."
                End If
                If Operation = OP_RUN And VBA.Len(mReconMessage) > 0 Then
                    Message = Message & vbLf & vbLf & mReconMessage
                End If
        End Select

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Raise a cleanup failure in silent mode, or add it to the message
        If VBA.Len(CleanupDetails) > 0 Then
            If gSilent Then
                Err.Raise ERR_CLEANUP_FAILED, "M_Main.ReportOutcome", CleanupDetails
            End If
            Message = Message & vbLf & vbLf & "Excel settings not fully restored: " & CleanupDetails
        End If
    'Show the message, or print it in silent mode
        Notify Message, IIf(Completed, vbInformation, vbExclamation)

End Function

Private Sub ReportFailure( _
    ByVal ErrorNumber As Long, _
    ByVal ErrorSource As String, _
    ByVal ErrorDescription As String, _
    ByVal CleanupDetails As String)
'
'------------------------------------------------------------------------------
'                          REPORT A FAILED OPERATION
'------------------------------------------------------------------------------
' PURPOSE
'   Show an error that stopped an operation, or raise it in silent mode,
'   with any cleanup failure appended.
'
' ERROR POLICY
'   Raises the given error number and source in silent mode.
'
' DEPENDENCIES
'   Notify
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Description             As String       'Description with the cleanup failures

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Append any cleanup failure to the description
        Description = ErrorDescription
        If VBA.Len(CleanupDetails) > 0 Then
            Description = Description & " Excel settings not fully restored: " & CleanupDetails
        End If
    'Raise the error in silent mode
        If gSilent Then
            Err.Raise ErrorNumber, ErrorSource, Description
        End If
    'Otherwise show it
        Notify "The operation failed." & vbLf & vbLf & "Error " & ErrorNumber & " in " & _
            ErrorSource & ":" & vbLf & Description, vbCritical

End Sub

Private Sub Notify(ByVal Message As String, ByVal Style As VbMsgBoxStyle)

'
'------------------------------------------------------------------------------
'                                SHOW A MESSAGE
'------------------------------------------------------------------------------
' PURPOSE
'   Show a message box, or print to the Immediate window in silent mode.
'
' UPDATED
'   2026-10-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' NOTIFY
'------------------------------------------------------------------------------
    'Print on one line in silent mode, otherwise show a message box
        If gSilent Then
            Debug.Print MSG_TITLE & ": " & Replace(Message, vbLf, " ")
        Else
            MsgBox Message, Style, MSG_TITLE
        End If

End Sub
