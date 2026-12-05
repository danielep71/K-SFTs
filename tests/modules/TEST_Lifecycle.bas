Attribute VB_Name = "TEST_Lifecycle"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Lifecycle
'------------------------------------------------------------------------------
' PURPOSE
'   Lifecycle suite of M_Main in Excel: each operation of the workbook (a run,
'   a validation, a clearing, a run that fails and a run that stops) leaves
'   calculation mode, events and screen updating as it found them, a run that
'   fails or stops leaves no result of an earlier run, and a rerun gives the
'   same results.
'
' WHY THIS EXISTS
'   tools/run_scenarios.py shows the lifecycle of the outputs in LibreOffice,
'   which has no Application.Calculation, EnableEvents or ScreenUpdating to
'   restore. Only Excel can show that the application state is restored on
'   success and on failure (#176).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Runs seven cases in a fixed order between TEST_Harness.BeginRun and
'   TEST_Harness.EndRun, on the inputs of the workbook it is run in:
'     - run-restores-automatic-state and run-restores-manual-state:
'       RunSFT_Silent from two different starting states
'     - validate-restores-state and clear-restores-state: ValidateInputs and
'       ClearOutputs, from the default state
'     - failed-run-restores-state: a workbook name that the engine needs to
'       write Checks is missing, which ends the run with an error
'     - stopped-run-withdraws-results: a regime other than CRR, which stops
'       the run
'     - rerun-keeps-results: two runs give the same total and the same rows
'   A case that changes an input puts it back, and the workbook is left with
'   the results of a run of its own inputs.
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises ERR_TEST_FAILED,
'   or the unexpected error that escaped the runner. A refused start raises
'   TEST_Harness.ERR_TEST_DIRTY_START. A case that fails records its
'   error first, then restores the application state and the inputs.
'
' DEPENDENCIES
'   TEST_Harness; M_Main and the sheets Params and Results of the template;
'   the VBA and Excel object models.
'
' NOTES
'   Needs a development workbook (tools/Sync-KSFT-VBA.ps1, Development mode),
'   whose inputs are those of the template. The cases write to one input of
'   Params and delete one workbook name, and put both back; they never save
'   the workbook.
'
' PUBLIC SURFACE
'   RunLifecycleTests is the documented test entry point. Option Private
'   Module keeps it out of the workbook's external surface.
'
' STATE OWNERSHIP
'   Owns the application state at the start of the run, the original text of
'   each input a case changes and the name a case deletes, and puts them back.
'
' USAGE
'   In a development workbook holding the modules of tests/modules/, type
'   TEST_Lifecycle.RunLifecycleTests in the Immediate window.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-04
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME                As String = "lifecycle"         'Suite name written to the log
    Private Const EXPECTED_CASES            As Long = 7                     'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS       As Long = 30                    'Assertions a complete run evaluates

    'Names of the workbook cells the cases read and change
    Private Const NAME_CHECKS               As String = "Checks_Header"     'First header cell of Checks
    Private Const NAME_REGIME               As String = "Regime"            'Regime of the run
    Private Const NAME_RESULTS              As String = "Results_Header"    'First header cell of Results
    Private Const HEADER_E_STAR             As String = "E* (EAD)"          'Header of the exposure column
    Private Const TOTAL_LABEL               As String = "TOTAL"             'Start of the label of the total row

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mStartCalculation               As XlCalculation    'Calculation mode when the suite started
    Private mStartEvents                    As Boolean          'EnableEvents when the suite started
    Private mStartScreen                    As Boolean          'ScreenUpdating when the suite started
    Private mOriginalNames                  As Collection       'Names of the inputs a case changed
    Private mOriginalTexts                  As Collection       'Their text before the change
    Private mRemovedName                    As String           'Workbook name a case deleted; empty for none
    Private mRemovedRefersTo                As String           'What the deleted name referred to


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunLifecycleTests()

'
'------------------------------------------------------------------------------
'                           RUN THE LIFECYCLE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Run the lifecycle suite. A passing run ends with
'   RESULT=PASS; suite=lifecycle; operation=PASS; completeness=COMPLETE;
'   cases=7; assertions=30; failures=0; cleanup=PASS; recovery=NONE.
'
' WHY THIS EXISTS
'   It is the documented test entry point of the suite.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs every case in NORMAL mode.
'
' ERROR POLICY
'   As RunSuite: a run that does not pass raises ERR_TEST_FAILED or the
'   unexpected error that escaped the runner; a refused start raises
'   TEST_Harness.ERR_TEST_DIRTY_START.
'
' DEPENDENCIES
'   RunSuite
'
' NOTES
'   Typical call, in the Immediate window:
'
'       TEST_Lifecycle.RunLifecycleTests
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run every case in NORMAL mode
        RunSuite

End Sub

'
'------------------------------------------------------------------------------
'
'                                    RUNNER
'
'------------------------------------------------------------------------------
'

Private Sub RunSuite()

'
'------------------------------------------------------------------------------
'                           RUN EVERY CASE IN ORDER
'------------------------------------------------------------------------------
' PURPOSE
'   Capture the application state, start the run, run the cases in a fixed
'   order and end the run with the error that escaped a case, if any.
'
' WHY THIS EXISTS
'   The harness checks that Excel's settings are as they were at BeginRun;
'   the cases need the same values to put the application back.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1. Captures Calculation, EnableEvents and ScreenUpdating.
'   2. Starts the run and runs the seven cases.
'   3. Puts the inputs and the application state back, and ends the run.
'
' ERROR POLICY
'   A refused start propagates before the handler is set. An error escaping a
'   case is passed to EndRun, which raises it or ERR_TEST_FAILED.
'
' DEPENDENCIES
'   TEST_Harness.BeginRun and EndRun; the Case procedures.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.RunSuite"

    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Capture the application state the cases put back
        mStartCalculation = Application.Calculation
        mStartEvents = Application.EnableEvents
        mStartScreen = Application.ScreenUpdating
    'Forget the inputs of an earlier run
        Set mOriginalNames = New Collection
        Set mOriginalTexts = New Collection
    'Start the run; a refused start propagates before the handler is set
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS
    'Pass an error escaping a case to EndRun
        On Error GoTo RunFailed

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case in a fixed order
        CaseRunRestoresAutomaticState
        CaseRunRestoresManualState
        CaseValidateRestoresState
        CaseClearRestoresState
        CaseFailedRunRestoresState
        CaseStoppedRunWithdrawsResults
        CaseRerunKeepsResults

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore normal error handling
        On Error GoTo 0
    'Put the inputs and the application state back, whatever happened; a
    'failure here must not stop the run from ending
        On Error Resume Next
        RestoreInputs
        RestoreApplication
        On Error GoTo 0
    'End the run with the captured error, if any
        TEST_Harness.EndRun ErrNumber, ErrSource, ErrDescription
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
RunFailed:
    'Capture the error that escaped a case
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'End the run through the exit path
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                                     CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseRunRestoresAutomaticState()

'
'------------------------------------------------------------------------------
'                      CHECK A RUN FROM THE DEFAULT STATE
'------------------------------------------------------------------------------
' PURPOSE
'   A run that completes ends with the line OK and leaves automatic
'   calculation, events and screen updating on. 4 assertions.
'
' WHY THIS EXISTS
'   M_Main.ExecuteOperation switches all three off for the run and has to
'   switch them back on.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets automatic calculation, events and screen updating on, runs
'   RunSFT_Silent and compares the three settings with what was set.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then the
'   application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseRunRestoresAutomaticState"

    Dim ResultLine      As String   'Line the run returned

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case and the default state
        TEST_Harness.BeginCase "run-restores-automatic-state"
        StartState xlCalculationAutomatic, True, True
    'Run the engine
        ResultLine = M_Main.RunSFT_Silent()
    'The run completed
        TEST_Harness.AssertTrue "result-line-ok", VBA.Left$(ResultLine, 2) = "OK", _
            "The run returned: " & ResultLine
    'Calculation mode is back to automatic
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationAutomatic, "Calculation differs after the run"
    'Events are back on
        TEST_Harness.AssertTrue "events-restored", Application.EnableEvents, _
            "EnableEvents differs after the run"
    'Screen updating is back on
        TEST_Harness.AssertTrue "screen-updating-restored", Application.ScreenUpdating, _
            "ScreenUpdating differs after the run"
    'Put the application state back
        RestoreApplication

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put the inputs and the application state back, ignoring a failure
        On Error Resume Next
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseRunRestoresManualState()

'
'------------------------------------------------------------------------------
'                     CHECK A RUN FROM MANUAL CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   A run that completes leaves manual calculation, events off and screen
'   updating off as it found them, not as the default. 4 assertions.
'
' WHY THIS EXISTS
'   A user may work in manual calculation with events off; the run must not
'   leave them on.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets manual calculation, events and screen updating off, runs
'   RunSFT_Silent and compares the three settings with what was set.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then the
'   application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseRunRestoresManualState"

    Dim ResultLine      As String   'Line the run returned

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case and the manual state
        TEST_Harness.BeginCase "run-restores-manual-state"
        StartState xlCalculationManual, False, False
    'Run the engine
        ResultLine = M_Main.RunSFT_Silent()
    'The run completed
        TEST_Harness.AssertTrue "result-line-ok", VBA.Left$(ResultLine, 2) = "OK", _
            "The run returned: " & ResultLine
    'Calculation mode is still manual
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationManual, "Calculation differs after the run"
    'Events are still off
        TEST_Harness.AssertTrue "events-restored", Not Application.EnableEvents, _
            "EnableEvents differs after the run"
    'Screen updating is still off
        TEST_Harness.AssertTrue "screen-updating-restored", Not Application.ScreenUpdating, _
            "ScreenUpdating differs after the run"
    'Put the application state back
        RestoreApplication

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put the inputs and the application state back, ignoring a failure
        On Error Resume Next
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseValidateRestoresState()

'
'------------------------------------------------------------------------------
'                         CHECK A VALIDATION-ONLY RUN
'------------------------------------------------------------------------------
' PURPOSE
'   ValidateInputs leaves automatic calculation, events and screen updating
'   on as it found them. 3 assertions.
'
' WHY THIS EXISTS
'   The validation shares the operation of the run and its restoration, with
'   a different engine call. The operation sets manual calculation and events
'   and screen updating off itself, so the case starts from the default
'   state, where a restoration that did not happen would show.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets automatic calculation, events and screen updating on, puts M_Main in
'   silent mode, runs ValidateInputs and compares the three settings.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent
'   mode, the application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.ValidateInputs and M_Main.gSilent; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseValidateRestoresState"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case and the default state
        TEST_Harness.BeginCase "validate-restores-state"
        StartState xlCalculationAutomatic, True, True
    'Validate without a message box
        M_Main.gSilent = True
        M_Main.ValidateInputs
        M_Main.gSilent = False
    'Calculation mode is back to automatic
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationAutomatic, "Calculation differs after the validation"
    'Events are back on
        TEST_Harness.AssertTrue "events-restored", Application.EnableEvents, _
            "EnableEvents differs after the validation"
    'Screen updating is back on
        TEST_Harness.AssertTrue "screen-updating-restored", Application.ScreenUpdating, _
            "ScreenUpdating differs after the validation"
    'Put the application state back
        RestoreApplication

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put silent mode, the inputs and the application state back, ignoring a failure
        On Error Resume Next
        M_Main.gSilent = False
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseClearRestoresState()

'
'------------------------------------------------------------------------------
'                      CHECK THE CLEARING OF THE OUTPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   ClearOutputs empties Results and leaves automatic calculation, events and
'   screen updating on as it found them. 4 assertions.
'
' WHY THIS EXISTS
'   The clearing is the third operation of M_Main and the only one that does
'   not read the inputs.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine so that Results holds rows, sets automatic calculation,
'   events and screen updating on, runs ClearOutputs in silent mode and
'   compares the three settings and the first row of Results.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent
'   mode, the application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent, ClearOutputs and gSilent; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseClearRestoresState"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case, fill Results, then set the default state
        TEST_Harness.BeginCase "clear-restores-state"
        M_Main.RunSFT_Silent
        StartState xlCalculationAutomatic, True, True
    'Clear without a message box
        M_Main.gSilent = True
        M_Main.ClearOutputs
        M_Main.gSilent = False
    'Results holds no row
        TEST_Harness.AssertTrue "results-cleared", ResultsEmpty(), "Results still holds a row"
    'Calculation mode is back to automatic
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationAutomatic, "Calculation differs after the clearing"
    'Events are back on
        TEST_Harness.AssertTrue "events-restored", Application.EnableEvents, _
            "EnableEvents differs after the clearing"
    'Screen updating is back on
        TEST_Harness.AssertTrue "screen-updating-restored", Application.ScreenUpdating, _
            "ScreenUpdating differs after the clearing"
    'Put the application state back
        RestoreApplication

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put silent mode, the inputs and the application state back, ignoring a failure
        On Error Resume Next
        M_Main.gSilent = False
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseFailedRunRestoresState()

'
'------------------------------------------------------------------------------
'                        CHECK A RUN THAT ENDS IN ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   A missing workbook name for the Checks table ends the run with the error
'   of a Checks sheet that cannot be written, withdraws the results of the
'   run before, leaves the application state as it found it, and the next run
'   with the name put back completes. 6 assertions.
'
' WHY THIS EXISTS
'   A failure is the path on which a restoration is most likely to be
'   skipped, and results of an earlier run must not look current. The case
'   starts from the default state, which the operation changes while it runs.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine so that Results holds rows, deletes the name of the
'   Checks table, sets automatic calculation, events and screen updating on
'   and runs RunSFT_Silent, which raises. Compares the error, the three
'   settings and Results, puts the name back and runs again.
'
' ERROR POLICY
'   The error of the run is captured and asserted, not raised. Any other
'   error is recorded as an error of the case, then the application state
'   and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent; RemoveName; CORE_Config.ERR_CHECKS_WRITE;
'   TEST_Harness.
'
' NOTES
'   The engine cannot report on Checks without the name, so the run ends in
'   a raised error, the documented path of a run that fails: it is the one
'   failure that can be caused from outside the engine. A text in a date does
'   not do it (#351): it stops the run with a message.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseFailedRunRestoresState"

    Dim ResultLine      As String   'Line the run returned
    Dim RaisedError     As Long     'Err.Number right after the failing run

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case, fill Results, then delete the Checks name and set the default state
        TEST_Harness.BeginCase "failed-run-restores-state"
        M_Main.RunSFT_Silent
        RemoveName NAME_CHECKS
        StartState xlCalculationAutomatic, True, True
    'Run the engine and capture the error it raises
        On Error Resume Next
        ResultLine = M_Main.RunSFT_Silent()
        RaisedError = Err.Number
        On Error GoTo CaseFailed
    'The run raised the error of a Checks sheet that cannot be written
        TEST_Harness.AssertRaised "checks-write-error-raised", CORE_Config.ERR_CHECKS_WRITE, RaisedError
    'Calculation mode is back to automatic
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationAutomatic, "Calculation differs after the failed run"
    'Events are back on
        TEST_Harness.AssertTrue "events-restored", Application.EnableEvents, _
            "EnableEvents differs after the failed run"
    'Screen updating is back on
        TEST_Harness.AssertTrue "screen-updating-restored", Application.ScreenUpdating, _
            "ScreenUpdating differs after the failed run"
    'Nothing of the earlier run is left on Results
        TEST_Harness.AssertTrue "results-withdrawn", ResultsEmpty(), "Results still holds a row"
    'Put the name and the application state back, then run again
        RestoreInputs
        RestoreApplication
        ResultLine = M_Main.RunSFT_Silent()
    'The run with the name put back completes
        TEST_Harness.AssertTrue "recovers-after-error", VBA.Left$(ResultLine, 2) = "OK", _
            "The run returned: " & ResultLine

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put the inputs and the application state back, ignoring a failure
        On Error Resume Next
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseStoppedRunWithdrawsResults()

'
'------------------------------------------------------------------------------
'                            CHECK A RUN THAT STOPS
'------------------------------------------------------------------------------
' PURPOSE
'   A regime other than CRR stops the run with the line STOPPED, withdraws
'   the results of the run before and leaves the application state as it
'   found it; the next run with the regime put back completes. 6 assertions.
'
' WHY THIS EXISTS
'   A stopped run is not an error of VBA: it ends through a different path
'   than a failed run, and has to leave the same state.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine so that Results holds rows, sets the regime to BCBS and
'   the default state, runs RunSFT_Silent and compares the line, Results and
'   the three settings, puts the regime back and runs again.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then the
'   application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent; ChangeInput; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseStoppedRunWithdrawsResults"

    Dim ResultLine      As String   'Line the run returned

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case, fill Results, then change the regime and set the default state
        TEST_Harness.BeginCase "stopped-run-withdraws-results"
        M_Main.RunSFT_Silent
        ChangeInput NAME_REGIME, "BCBS"
        StartState xlCalculationAutomatic, True, True
    'Run the engine
        ResultLine = M_Main.RunSFT_Silent()
    'The run stopped
        TEST_Harness.AssertTrue "line-stopped", VBA.Left$(ResultLine, 7) = "STOPPED", _
            "The run returned: " & ResultLine
    'Nothing of the earlier run is left on Results
        TEST_Harness.AssertTrue "results-withdrawn", ResultsEmpty(), "Results still holds a row"
    'Calculation mode is back to automatic
        TEST_Harness.AssertTrue "calculation-restored", _
            Application.Calculation = xlCalculationAutomatic, "Calculation differs after the stopped run"
    'Events are back on
        TEST_Harness.AssertTrue "events-restored", Application.EnableEvents, _
            "EnableEvents differs after the stopped run"
    'Screen updating is back on
        TEST_Harness.AssertTrue "screen-updating-restored", Application.ScreenUpdating, _
            "ScreenUpdating differs after the stopped run"
    'Put the regime and the application state back, then run again
        RestoreInputs
        RestoreApplication
        ResultLine = M_Main.RunSFT_Silent()
    'The run with the regime put back completes
        TEST_Harness.AssertTrue "recovers-after-stop", VBA.Left$(ResultLine, 2) = "OK", _
            "The run returned: " & ResultLine

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put the inputs and the application state back, ignoring a failure
        On Error Resume Next
        RestoreInputs
        RestoreApplication

End Sub

Private Sub CaseRerunKeepsResults()

'
'------------------------------------------------------------------------------
'                       CHECK A RERUN OF THE SAME INPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Two runs of the same inputs give the same total exposure and the same
'   number of rows on Results. 3 assertions.
'
' WHY THIS EXISTS
'   A rerun that added rows, or changed a figure, would show that a run
'   leaves something of the one before.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine twice and compares the total of E* and the rows of the
'   second run with those of the first.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then the
'   application state and the inputs are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent; ResultsTotal and ResultsRows; TEST_Harness.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.CaseRerunKeepsResults"

    Dim FirstTotal      As Double   'Total E* after the first run
    Dim FirstRows       As Long     'Rows of Results after the first run

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case, run once and read the first results
        TEST_Harness.BeginCase "rerun-keeps-results"
        M_Main.RunSFT_Silent
        FirstTotal = ResultsTotal()
        FirstRows = ResultsRows()
    'The first run left a total
        TEST_Harness.AssertTrue "first-run-has-results", FirstTotal > 0#, _
            "The total of Results is " & VBA.CStr(FirstTotal)
    'Run again and compare
        M_Main.RunSFT_Silent
    'The total is the same
        TEST_Harness.AssertEqualDouble "same-total-exposure", FirstTotal, ResultsTotal()
    'The number of rows is the same
        TEST_Harness.AssertEqualDouble "same-row-count", VBA.CDbl(FirstRows), VBA.CDbl(ResultsRows())

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error first, while the error is still the live one
        TEST_Harness.RecordCaseError
    'Put the inputs and the application state back, ignoring a failure
        On Error Resume Next
        RestoreInputs
        RestoreApplication

End Sub

'
'------------------------------------------------------------------------------
'
'                                    HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub StartState( _
    ByVal StartCalculation As XlCalculation, _
    ByVal StartEvents As Boolean, _
    ByVal StartScreen As Boolean)
'
'------------------------------------------------------------------------------
'                          SET THE APPLICATION STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Set calculation mode, events and screen updating to the state a case
'   starts from.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET
'------------------------------------------------------------------------------
    'Set the three settings
        Application.Calculation = StartCalculation
        Application.EnableEvents = StartEvents
        Application.ScreenUpdating = StartScreen

End Sub

Private Sub RestoreApplication()

'
'------------------------------------------------------------------------------
'                        PUT THE APPLICATION STATE BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Set calculation mode, events and screen updating to their values when the
'   suite started.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Set the three settings
        Application.Calculation = mStartCalculation
        Application.EnableEvents = mStartEvents
        Application.ScreenUpdating = mStartScreen

End Sub

Private Sub ChangeInput( _
    ByVal CellName As String, _
    ByVal NewText As String)
'
'------------------------------------------------------------------------------
'                      CHANGE AN INPUT AND KEEP ITS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Write NewText in the single cell the workbook name CellName refers to,
'   and keep the cell's text so that RestoreInputs can put it back.
'
' WHY THIS EXISTS
'   A case must not leave a changed input in a workbook the user keeps.
'
' INPUTS
'   CellName
'     Name of a workbook name that refers to one cell of Params.
'
'   NewText
'     Text to write; a text that is not a formula stays text.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Unprotects the sheet when it is protected (M_Main protects it again at
'   its next operation), stores the cell's formula and name, and writes
'   NewText.
'
' ERROR POLICY
'   An error of the object model propagates to the case.
'
' DEPENDENCIES
'   The Excel object model.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target          As Range    'Cell the name refers to

'------------------------------------------------------------------------------
' CHANGE
'------------------------------------------------------------------------------
    'Find the cell and open its sheet
        Set Target = ThisWorkbook.Names(CellName).RefersToRange
        If Target.Worksheet.ProtectContents Then
            Target.Worksheet.Unprotect
        End If
    'Keep what the cell holds
        mOriginalNames.Add CellName
        mOriginalTexts.Add Target.Formula
    'Write the new text
        Target.Formula = NewText

End Sub

Private Sub RemoveName( _
    ByVal NameText As String)
'
'------------------------------------------------------------------------------
'                            DELETE A WORKBOOK NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Delete the workbook name NameText and keep what it referred to, so that
'   RestoreInputs can add it back.
'
' WHY THIS EXISTS
'   A missing name is a failure that can be caused from outside the engine.
'
' INPUTS
'   NameText
'     Name of a workbook name, such as Checks_Header.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the name and its reference in the module state, then deletes it.
'
' ERROR POLICY
'   An error of the object model propagates to the case.
'
' DEPENDENCIES
'   The Excel object model.
'
' NOTES
'   One name at a time: a second call replaces the stored one.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE
'------------------------------------------------------------------------------
    'Keep the name and what it referred to
        mRemovedName = NameText
        mRemovedRefersTo = ThisWorkbook.Names(NameText).RefersTo
    'Delete it
        ThisWorkbook.Names(NameText).Delete

End Sub

Private Sub RestoreInputs()

'
'------------------------------------------------------------------------------
'                         PUT THE CHANGED INPUTS BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Write back the text of each input ChangeInput changed, newest first, add
'   the name RemoveName deleted, and forget them.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position        As Long     'Position in the collections

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Add the deleted name back first, so that the next run can write Checks
        If VBA.LenB(mRemovedName) > 0 Then
            ThisWorkbook.Names.Add Name:=mRemovedName, RefersTo:=mRemovedRefersTo
            mRemovedName = vbNullString
            mRemovedRefersTo = vbNullString
        End If
    'Nothing else to put back before the first run
        If mOriginalNames Is Nothing Then
            Exit Sub
        End If
    'Write each text back, newest first
        For Position = mOriginalNames.Count To 1 Step -1
            ThisWorkbook.Names(VBA.CStr(mOriginalNames.Item(Position))).RefersToRange.Formula = _
                VBA.CStr(mOriginalTexts.Item(Position))
        Next Position
    'Forget them
        Set mOriginalNames = New Collection
        Set mOriginalTexts = New Collection

End Sub

Private Function ResultsEmpty() As Boolean

'
'------------------------------------------------------------------------------
'                        TELL WHETHER RESULTS IS EMPTY
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the first row under the header of Results holds nothing.
'
' RETURNS
'   True when the cell under the first header cell is empty.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Look at the cell under the first header cell
        ResultsEmpty = VBA.LenB(VBA.CStr(ThisWorkbook.Names(NAME_RESULTS).RefersToRange.Offset(1, 0).Value)) = 0

End Function

Private Function ResultsRows() As Long

'
'------------------------------------------------------------------------------
'                          COUNT THE ROWS OF RESULTS
'------------------------------------------------------------------------------
' PURPOSE
'   Count the rows under the header of Results, down to the last row that
'   holds a value in the first column of the table.
'
' RETURNS
'   The number of rows, 0 when there is none.
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header          As Range    'First header cell of Results
    Dim LastRow         As Long     'Last row holding a value in its column

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Find the last used row of the first column
        Set Header = ThisWorkbook.Names(NAME_RESULTS).RefersToRange
        LastRow = Header.Worksheet.Cells(Header.Worksheet.Rows.Count, Header.Column).End(xlUp).Row
    'Count the rows under the header
        If LastRow > Header.Row Then
            ResultsRows = LastRow - Header.Row
        End If

End Function

Private Function ResultsTotal() As Double

'
'------------------------------------------------------------------------------
'                      READ THE TOTAL EXPOSURE OF RESULTS
'------------------------------------------------------------------------------
' PURPOSE
'   Read E* of the first row of Results whose label starts with TOTAL.
'
' WHY THIS EXISTS
'   The rerun case compares the total of two runs, which is the figure that
'   sums every netting set.
'
' INPUTS
'   None
'
' RETURNS
'   E* of that row; -1 when the column or the row is not found.
'
' BEHAVIOR
'   Finds the exposure column among the first 40 columns of the header row,
'   then the first row under the header whose first cell starts with TOTAL.
'
' ERROR POLICY
'   An error of the object model propagates to the case.
'
' DEPENDENCIES
'   ResultsRows; the Excel object model.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Lifecycle.ResultsTotal"

    Dim Header          As Range    'First header cell of Results
    Dim ColumnIndex     As Long     'Column holding E*; 0 until found
    Dim Offset          As Long     'Offset from the header cell
    Dim RowIndex        As Long     'Row of the table
    Dim Label           As String   'Label in the first column of the row

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report "not found" unless the total is read
        ResultsTotal = -1#

'------------------------------------------------------------------------------
' FIND THE COLUMN
'------------------------------------------------------------------------------
    'Look for the header of the exposure column
        Set Header = ThisWorkbook.Names(NAME_RESULTS).RefersToRange
        For Offset = 0 To 39
            If VBA.CStr(Header.Offset(0, Offset).Value) = HEADER_E_STAR Then
                ColumnIndex = Header.Column + Offset
                Exit For
            End If
        Next Offset
        If ColumnIndex = 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ THE TOTAL
'------------------------------------------------------------------------------
    'Read E* of the first row labelled TOTAL
        For RowIndex = Header.Row + 1 To Header.Row + ResultsRows()
            Label = VBA.CStr(Header.Worksheet.Cells(RowIndex, Header.Column).Value)
            If VBA.Left$(Label, VBA.Len(TOTAL_LABEL)) = TOTAL_LABEL Then
                ResultsTotal = VBA.CDbl(Header.Worksheet.Cells(RowIndex, ColumnIndex).Value)
                Exit For
            End If
        Next RowIndex

End Function
