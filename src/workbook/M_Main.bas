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
'   CORE_Engine for the calculation and its run counters; M_Reconcile for
'   the reconciliation with the bank sheets after a completed run and for
'   LoadBankFile and ClearBankFigures, which fill and empty a bank sheet;
'   CORE_Util and CORE_Config for the output sheets and the error numbers.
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
'   filled row; ThisWorkbook.Workbook_BeforePrint calls it.
'   ReportingCurrencyChanged: offer to rebase the FX table when the
'   reporting currency changes; ThisWorkbook.Workbook_SheetChange calls it.
'   RebaseFxTable_Silent: rebase the FX table on a currency without a
'   dialog; returns a result line.
'   Auto_Open: run by Excel when the workbook opens; protects every sheet
'   for the user interface only and lets the row groups of the README sheet
'   expand and collapse.
'   The sheet buttons call these by name (RunSFT, ValidateInputs,
'   ClearOutputs, ShowSheetHelp, ToggleNavigationBar, LoadBankNettingSets,
'   LoadBankTransactions, ClearBankNettingSets, ClearBankTransactions).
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
'
' KNOWN DEVIATION
'   This module calls CORE_Engine and CORE_Util in src/core directly; the
'   repository structure routes src/workbook through the src/modules
'   facade, which has no engine entry point yet.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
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
'   2026-12-12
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
            Case "shHome"
                Text = "The start page: what K-SFTs calculates and what it refuses, the " & _
                    "steps of a run, each with a link to its sheet, and the state of the " & _
                    "workbook."
                Text = Text & vbLf & "- Last run: NOT RUN, COMPLETED, STOPPED, VALIDATED " & _
                    "(Validate inputs cleared the outputs) or CLEARED, with the summary line " & _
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
                Text = Text & vbLf & "- WARNING: accepted with an assumption, including " & _
                    "each difference from the regulatory parameter set (WHAT-IF)."
                Text = Text & vbLf & "- INFO: information only."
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
'   Reads the state of the bar from column A of the first sheet, protects
'   the sheets for the user interface only, then hides or shows column A
'   and the bar's shapes on every worksheet. The workbook's Saved flag and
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
'   2026-12-06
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
'   the first worksheet is not hidden.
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
'   Reads Columns(1).Hidden of the first worksheet. ApplyNavigationBar sets
'   it on every worksheet at once.
'
' ERROR POLICY
'   None: a workbook without a worksheet raises Excel's own error.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The bar is shown while column A is visible
        NavigationBarShown = Not ThisWorkbook.Worksheets(1).Columns(1).Hidden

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
'   On each worksheet: column A is hidden unless Shown; the two blocks of
'   the bar and the triangle that hides it follow Shown; the triangle that
'   shows it does the opposite. Keeps the workbook's Saved flag and screen
'   updating.
'
' ERROR POLICY
'   The first error is copied, the Saved flag and screen updating are
'   restored, and the error is raised again.
'
' DEPENDENCIES
'   None
'
' UPDATED
'   2026-12-06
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
    'state; the triangle that shows it does the opposite
        For Each Sheet In ThisWorkbook.Worksheets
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
'   FxTableRate, RebaseFxTable, RebaseMessage, Notify; CORE_Util for
'   NamedCell and SafeStr.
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
        Set Cell = CORE_Util.NamedCell(PRM_REPCCY)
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
'   RebaseFxTable; CORE_Util for NamedCell and SafeStr.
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
            If Not CORE_Util.NamedCell(PRM_REPCCY) Is Nothing Then
                Code = CORE_Util.SafeStr(CORE_Util.NamedCell(PRM_REPCCY).Value2)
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
'
' ERROR POLICY
'   A refusal is returned, not raised. An error puts every rate back and
'   is raised again.
'
' DEPENDENCIES
'   FxTableRate, ProtectSheets; CORE_Util for NamedCell, IsBlankCell and
'   SafeStr.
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
        Set Header = CORE_Util.NamedCell(NM_FX_TABLE)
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
'   CORE_Util for NamedCell, IsBlankCell and SafeStr.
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
        Set Header = CORE_Util.NamedCell(NM_FX_TABLE)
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
'                                   PRINTING
'
'------------------------------------------------------------------------------
'

Public Sub FitPrintAreas()

'
'------------------------------------------------------------------------------
'                  END THE PRINT AREAS AT THE LAST FILLED ROW
'------------------------------------------------------------------------------
' PURPOSE
'   End the print area of every worksheet of this workbook at its last
'   filled row, so that the empty rows of a table are not printed.
'
' WHY THIS EXISTS
'   The input tables hold thousands of formatted empty rows, and the output
'   tables grow with each run; a fixed print area would print the empty
'   rows or cut the filled ones. ThisWorkbook.Workbook_BeforePrint calls it
'   before every print and print preview.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each worksheet of this workbook: FitPrintArea. Every worksheet, not
'   only the selected ones: Excel does not tell the handler what it prints,
'   and Print Entire Workbook prints sheets that are not selected. The
'   workbook's Saved flag is kept, so that a print does not ask to save.
'
' ERROR POLICY
'   Best effort: an error leaves the print area as it was and is not
'   reported, so that it never stops the print.
'
' DEPENDENCIES
'   FitPrintArea
'
' NOTES
'   The template sets the print areas from column C, without the
'   navigation bar, and the rows repeated on every page
'   (tools/build_template.py, docs/LAYOUT.md); this moves only their last
'   row.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.FitPrintAreas"

    Dim ErrorNumber             As Long         'The error's number, not reported
    Dim WasSaved                As Boolean      'The Saved flag before the change
    Dim Sheet                   As Worksheet    'A worksheet of this workbook

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never stop the print
        On Error GoTo ErrorHandler
        WasSaved = ThisWorkbook.Saved

'------------------------------------------------------------------------------
' FIT EACH SELECTED SHEET
'------------------------------------------------------------------------------
    'Every worksheet of this workbook, whichever of them Excel prints
        For Each Sheet In ThisWorkbook.Worksheets
            FitPrintArea Sheet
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
'   again for the user interface only (ProtectSheets).
'
' WHY THIS EXISTS
'   Excel saves neither UserInterfaceOnly nor EnableOutlining with the
'   file, so the protection has to be applied again on opening.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ProtectSheets.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   ProtectSheets
'
' NOTES
'   Excel runs the macro by this name; it must not be renamed.
'
' UPDATED
'   2026-10-29
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
    'Protect every sheet for the user interface only
        ProtectSheets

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
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Leave the sheet as it is when it cannot be protected
        On Error GoTo Failed

'------------------------------------------------------------------------------
' PROTECT
'------------------------------------------------------------------------------
    'Keep sorting, filtering and inserting rows on the input sheets
        Select Case Sheet.Name
            Case SH_PARAMS, SH_NS, SH_TX, SH_BANKNS, SH_BANKTX
                Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                    UserInterfaceOnly:=True, AllowSorting:=True, AllowFiltering:=True, _
                    AllowInsertingRows:=True
            Case SH_RECON, SH_TXRECON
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
'   ProtectSheets, CORE_Engine.Calculate, M_Reconcile.ClearReconciliations,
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
                Completed = CORE_Engine.Calculate(True)
                mReconMessage = M_Reconcile.ReconcileAfterRun(Completed)
            Case OP_VALIDATE
                Completed = CORE_Engine.Calculate(False)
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
'   CORE_Util: ClearOutputBlock, GetSheet, OutputFirstRow, NamedCell;
'   M_Reconcile.ClearReconciliations
'
' UPDATED
'   2026-12-07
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
    'Empty the two reconciliation sheets
        M_Reconcile.ClearReconciliations "Outputs cleared " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & "."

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
'   Recalculate ReconSummary, the Dashboard and Home, in that order.
'
' WHY THIS EXISTS
'   In manual calculation mode Excel does not recalculate them when an
'   operation rewrites the outputs they read, and restoring the mode does
'   not either; they would show the state and figures of the run before.
'
' ERROR POLICY
'   Best effort: a missing sheet or a failed recalculation is skipped, so
'   that it never hides the outcome of the operation.
'
' UPDATED
'   2026-12-07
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
                    CORE_Engine.ErrorCount & " | warnings " & CORE_Engine.WarningCount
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
