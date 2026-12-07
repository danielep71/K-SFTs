Attribute VB_Name = "TEST_Buttons"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Buttons
'------------------------------------------------------------------------------
' PURPOSE
'   Button suite of the template in Excel: every sheet has its Help button at
'   the fixed place with the right macro assigned, the three commands sit in
'   their group on NettingSets, Transactions and Results with theirs, and a
'   click of each button does what the button says.
'
' WHY THIS EXISTS
'   The shapes are written into the template as XML (tools/build_template.py)
'   and tools/test_template_buttons.py checks them without Excel. Only Excel
'   can show that each shape still has its macro after the import, sits where
'   the XML puts it, and runs the operation it is named for (#340).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Runs nine cases in a fixed order between TEST_Harness.BeginRun and
'   TEST_Harness.EndRun, on the inputs of the workbook it is run in:
'     - help-on-every-sheet: btn_Help exists on all 18 sheets, runs
'       ShowSheetHelp and is at the same place
'     - commands-in-groups: btn_Group holds btn_RunSFT, btn_ValidateInputs
'       and btn_ClearOutputs, each with its macro
'     - click-run-button, click-validate-button and click-clear-button:
'       the click of the shape, made as Excel makes it (Application.Run of
'       the shape's OnAction, the sheet active), does what the button says
'     - click-help-button: the click of Help on every sheet raises nothing
'     - press-feedback: a pressed button moves 2 pixels down and to the right
'       and changes colour, and goes back to its place and colour when released
'     - navigation-bar: every sheet has the shapes of the navigation bar, its two
'       triangles run ToggleNavigationBar, and the clicks hide and show column A
'       and every shape of the bar on every sheet
'     - ribbon: every Go to control of the K-SFTs Ribbon tab maps to the
'       code name of a sheet of this workbook, and the command controls map
'       to the macros of the sheet buttons (M_Ribbon.RibbonSheet and
'       RibbonMacro); Excel does not let VBA read the Ribbon itself, so the
'       tab and its clicks are looked at by hand
'   A click is made in silent mode, so no message box opens. The mouse itself,
'   the look of a shape and the protection of the sheet are not simulated.
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises ERR_TEST_FAILED,
'   or the unexpected error that escaped the runner. A refused start raises
'   TEST_Harness.ERR_TEST_DIRTY_START. A case that fails records its error
'   first, then restores silent mode, the application state and the active
'   sheet.
'
' DEPENDENCIES
'   TEST_Harness; M_Main (RunSFT, ValidateInputs, ClearOutputs,
'   ShowSheetHelp, ToggleNavigationBar, NavigationBarShown, RunSFT_Silent and gSilent),
'   M_Ribbon (RibbonSheet, RibbonMacro) and the sheets of the template;
'   the VBA and Excel object models.
'
' NOTES
'   Needs a development workbook (tools/Sync-KSFT-VBA.ps1, Development mode),
'   whose inputs are those of the template. The clicks of the commands change
'   the output sheets, which the suite leaves as its last case found them
'   (cleared); it never saves the workbook.
'
' PUBLIC SURFACE
'   RunButtonTests is the documented test entry point. Option Private Module
'   keeps it out of the workbook's external surface.
'
' STATE OWNERSHIP
'   Owns the application state and the active sheet at the start of the run,
'   and puts them back.
'
' USAGE
'   In a development workbook holding the modules of tests/modules/, type
'   TEST_Buttons.RunButtonTests in the Immediate window.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME                As String = "buttons"           'Suite name written to the log
    Private Const EXPECTED_CASES            As Long = 9                     'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS       As Long = 20                    'Assertions a complete run evaluates

    'The sheets of the template, in tab order, and the three that carry commands
    Private Const HELP_SHEETS               As String = "Home,Params,NettingSets,Transactions,Dashboard," & _
        "Results,Positions,LegCalc,Checks,BankNettingSets,Reconciliation,BankTransactions," & _
        "TransactionReconciliation,ReconSummary,TestCatalogue,FormulaTest,Basel_vs_CRR,README"
    Private Const COMMAND_SHEETS            As String = "NettingSets,Transactions,Results"

    'The shapes and their macros
    Private Const HELP_BUTTON               As String = "btn_Help"          'Help shape of every sheet
    Private Const HELP_MACRO                As String = "ShowSheetHelp"     'Macro of Help
    Private Const GROUP_NAME                As String = "btn_Group"         'Group of the commands of a sheet
    Private Const COMMAND_BUTTONS           As String = "btn_RunSFT,btn_ValidateInputs,btn_ClearOutputs"
    Private Const COMMAND_MACROS            As String = "RunSFT,ValidateInputs,ClearOutputs"

    'The press of a button: how far it moves and how far it may differ from that
    Private Const PRESS_OFFSET_POINTS       As Double = 1.5                 'Distance of a pressed shape, in points
    Private Const PRESS_TOLERANCE_POINTS    As Double = 0.05                'Distance counted as the same distance

    'The fixed place of Help from the top left corner of the sheet, in points
    '(1,368 px and 33 px at 96 dpi), and the distance that still counts as the place
    Private Const HELP_LEFT_POINTS          As Double = 1026#               'Left edge of Help
    Private Const HELP_TOP_POINTS           As Double = 24.75               'Top edge of Help
    Private Const PLACE_TOLERANCE_POINTS    As Double = 3#                  'Distance counted as the same place

    'The shapes of the navigation bar and the macro of its two triangles
    Private Const NAV_SHAPES                As String = "NavBarTop,NavBar,NavBarHide,NavBarShow"
    Private Const NAV_TOGGLE_MACRO          As String = "ToggleNavigationBar"   'Macro of both triangles
    Private Const NAV_TOGGLE_HIDE           As String = "NavBarHide"        'Triangle that hides the bar
    Private Const NAV_TOGGLE_SHOW           As String = "NavBarShow"        'Triangle that shows the bar

    'The controls of the K-SFTs Ribbon tab (src/workbook/customUI14.xml) and the macros of the commands
    Private Const RIBBON_GO_CONTROLS        As String = "sfGo,sfGoHome,sfDashboard,sfGoDashboard,sfHelpReadme,sfGoREADME," & _
        "sfHelpChecks,sfGoChecks,sfGoParams,sfGoNettingSets,sfGoTransactions," & _
        "sfGoResults,sfGoPositions,sfGoLegCalc,sfGoBankNettingSets," & _
        "sfGoReconciliation,sfGoBankTransactions,sfGoTransactionReconciliation," & _
        "sfGoReconSummary,sfGoTestCatalogue,sfGoFormulaTest,sfGoBaselvsCRR"
    Private Const RIBBON_COMMAND_CONTROLS   As String = "sfRun,sfRunMenuRun,sfValidateInputs,sfClearOutputs," & _
        "sfImportBankNettingSets,sfImportBankTransactions,sfClearBankNettingSets,sfClearBankTransactions," & _
        "sfNavigationBar,sfHelp"
    Private Const RIBBON_COMMAND_MACROS     As String = "RunSFT,RunSFT,ValidateInputs,ClearOutputs," & _
        "LoadBankNettingSets,LoadBankTransactions,ClearBankNettingSets,ClearBankTransactions," & _
        "ToggleNavigationBar,ShowSheetHelp"

    'Names of the workbook cells the cases read
    Private Const NAME_CHECKS               As String = "Checks_Header"     'First header cell of Checks
    Private Const NAME_RESULTS              As String = "Results_Header"    'First header cell of Results

    'Error raised by a case that cannot find a shape it needs
    Private Const ERR_BUTTON_MISSING        As Long = 5201                  'Added to vbObjectError

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mStartCalculation               As XlCalculation    'Calculation mode when the suite started
    Private mStartEvents                    As Boolean          'EnableEvents when the suite started
    Private mStartScreen                    As Boolean          'ScreenUpdating when the suite started
    Private mStartSheet                     As Object           'Sheet that was active when the suite started


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunButtonTests()

'
'------------------------------------------------------------------------------
'                            RUN THE BUTTON SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Run the button suite. A passing run ends with
'   RESULT=PASS; suite=buttons; operation=PASS; completeness=COMPLETE;
'   cases=9; assertions=20; failures=0; cleanup=PASS; recovery=NONE.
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
'       TEST_Buttons.RunButtonTests
'
' UPDATED
'   2026-12-06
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
'   Capture the application state and the active sheet, start the run, run the
'   cases in a fixed order and end the run with the error that escaped a case,
'   if any.
'
' WHY THIS EXISTS
'   The harness checks that Excel's settings are as they were at BeginRun;
'   the cases need the same values, and the sheet that was active, to put the
'   workbook back after the clicks.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   1. Captures Calculation, EnableEvents, ScreenUpdating and the active sheet.
'   2. Starts the run and runs the nine cases.
'   3. Puts silent mode, the application state and the active sheet back, and
'      ends the run.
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
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.RunSuite"

    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Capture the application state and the sheet the cases put back
        mStartCalculation = Application.Calculation
        mStartEvents = Application.EnableEvents
        mStartScreen = Application.ScreenUpdating
        Set mStartSheet = ActiveSheet
    'Start the run; a refused start propagates before the handler is set
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS
    'Pass an error escaping a case to EndRun
        On Error GoTo RunFailed

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case in a fixed order
        CaseHelpOnEverySheet
        CaseCommandsInGroups
        CaseClickRunButton
        CaseClickValidateButton
        CaseClickClearButton
        CaseClickHelpButton
        CasePressFeedback
        CaseNavigationBar
        CaseRibbon

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore normal error handling
        On Error GoTo 0
    'Put silent mode, the application state and the sheet back, whatever
    'happened; a failure here must not stop the run from ending
        On Error Resume Next
        RestoreWorkbook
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

Private Sub CaseHelpOnEverySheet()

'
'------------------------------------------------------------------------------
'                    CHECK THE HELP BUTTON OF EVERY SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Every sheet of the template has the shape btn_Help, which runs
'   ShowSheetHelp and sits at the fixed place. 2 assertions.
'
' WHY THIS EXISTS
'   The shape is written as an absolute anchor in the template XML; Excel has
'   to keep its macro and its place when it opens the workbook.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Visits the 18 sheets and collects the ones that lack the sheet, the
'   shape or the macro, the ones whose macro is bound to another workbook,
'   and the ones whose shape is more than the tolerance away from the fixed
'   place. An empty list passes.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back.
'
' DEPENDENCIES
'   FindSheet, FindButton, MacroOf, BoundHere; TEST_Harness.
'
' NOTES
'   The lists name the sheets, so a failure says which sheet to look at.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseHelpOnEverySheet"

    Dim SheetName       As Variant  'Each sheet name
    Dim Sheet           As Object   'The sheet
    Dim Button          As Object   'Its Help shape
    Dim Unassigned      As String   'Sheets without the shape or the macro
    Dim Misplaced       As String   'Sheets whose shape is not at the fixed place

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "help-on-every-sheet"
    'Look at the Help shape of each sheet
        For Each SheetName In VBA.Split(HELP_SHEETS, ",")
            Set Sheet = FindSheet(VBA.CStr(SheetName))
            If Sheet Is Nothing Then
                Unassigned = Unassigned & SheetName & " (no sheet); "
            Else
                Set Button = FindButton(Sheet, HELP_BUTTON, vbNullString)
                If Button Is Nothing Then
                    Unassigned = Unassigned & SheetName & " (no Help); "
                ElseIf MacroOf(Button) <> HELP_MACRO Then
                    Unassigned = Unassigned & SheetName & " (macro " & Button.OnAction & "); "
                ElseIf Not BoundHere(Button) Then
                    Unassigned = Unassigned & SheetName & " (bound to " & Button.OnAction & "); "
                ElseIf Not AtHelpPlace(Button) Then
                    Misplaced = Misplaced & SheetName & " (" & Button.Left & ", " & Button.Top & "); "
                End If
            End If
        Next SheetName
    'Every sheet has the shape and the macro
        TEST_Harness.AssertEqualText "help-assigned-on-every-sheet", vbNullString, Unassigned
    'Every shape is at the fixed place
        TEST_Harness.AssertEqualText "help-at-the-fixed-place", vbNullString, Misplaced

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseCommandsInGroups()

'
'------------------------------------------------------------------------------
'                     CHECK THE COMMAND SHAPES OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   NettingSets, Transactions and Results each have one group btn_Group of
'   three shapes, each with its macro. 2 assertions.
'
' WHY THIS EXISTS
'   The commands are shapes inside a group; Excel has to keep the group and
'   the macro of each member when it opens the workbook.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Visits the three sheets and collects the ones without the group or with
'   a group of another size, and the members whose macro is not the one
'   named for them or is bound to another workbook. An empty list passes.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back.
'
' DEPENDENCIES
'   FindSheet, FindButton, MacroOf, BoundHere; TEST_Harness.
'
' NOTES
'   The lists name the sheets and the shapes.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseCommandsInGroups"

    Dim Buttons         As Variant  'Names of the command shapes
    Dim Macros          As Variant  'Their macros
    Dim SheetName       As Variant  'Each sheet name
    Dim Sheet           As Object   'The sheet
    Dim Group           As Object   'Its group
    Dim Button          As Object   'Each member
    Dim Index           As Long     'Position of the member
    Dim NoGroup         As String   'Sheets without a group of three shapes
    Dim WrongMacro      As String   'Members without their macro

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "commands-in-groups"
        Buttons = VBA.Split(COMMAND_BUTTONS, ",")
        Macros = VBA.Split(COMMAND_MACROS, ",")
    'Look at the group of each sheet
        For Each SheetName In VBA.Split(COMMAND_SHEETS, ",")
            Set Sheet = FindSheet(VBA.CStr(SheetName))
            Set Group = Nothing
            If Not Sheet Is Nothing Then
                Set Group = FindButton(Sheet, GROUP_NAME, vbNullString)
            End If
            If Group Is Nothing Then
                NoGroup = NoGroup & SheetName & " (no group); "
            ElseIf Group.GroupItems.Count <> UBound(Buttons) + 1 Then
                NoGroup = NoGroup & SheetName & " (" & Group.GroupItems.Count & " shapes); "
            Else
                For Index = 0 To UBound(Buttons)
                    Set Button = FindButton(Sheet, VBA.CStr(Buttons(Index)), GROUP_NAME)
                    If Button Is Nothing Then
                        WrongMacro = WrongMacro & SheetName & "." & Buttons(Index) & " (missing); "
                    ElseIf MacroOf(Button) <> Macros(Index) Then
                        WrongMacro = WrongMacro & SheetName & "." & Buttons(Index) & _
                            " (macro " & Button.OnAction & "); "
                    ElseIf Not BoundHere(Button) Then
                        WrongMacro = WrongMacro & SheetName & "." & Buttons(Index) & _
                            " (bound to " & Button.OnAction & "); "
                    End If
                Next Index
            End If
        Next SheetName
    'Each of the three sheets has its group
        TEST_Harness.AssertEqualText "command-groups-present", vbNullString, NoGroup
    'Each member has its macro
        TEST_Harness.AssertEqualText "command-macros-assigned", vbNullString, WrongMacro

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseClickRunButton()

'
'------------------------------------------------------------------------------
'                        CLICK THE RUN SFT BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   The click of btn_RunSFT on Results fills Results and leaves automatic
'   calculation, events and screen updating on as it found them. 2 assertions.
'
' WHY THIS EXISTS
'   The click is the way a user runs the engine; the shape has to reach
'   RunSFT through its assigned macro.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the outputs, sets automatic calculation, events and screen
'   updating on, clicks the shape in silent mode and compares Results and the
'   three settings.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back.
'
' DEPENDENCIES
'   M_Main.ClearOutputs and gSilent; ClickButton, RequireButton,
'   ResultsRows; TEST_Harness.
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
    Const PROC_NAME     As String = "TEST_Buttons.CaseClickRunButton"

    Dim Sheet           As Object   'Results
    Dim Button          As Object   'The shape

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case with empty outputs and the default state
        TEST_Harness.BeginCase "click-run-button"
        M_Main.gSilent = True
        M_Main.ClearOutputs
        StartState xlCalculationAutomatic, True, True
    'Find the shape, then click it
        Set Sheet = FindSheet("Results")
        Set Button = RequireButton(Sheet, "btn_RunSFT", GROUP_NAME, PROC_NAME)
        ClickButton Sheet, Button
        M_Main.gSilent = False
    'Results holds rows
        TEST_Harness.AssertTrue "click-run-fills-results", ResultsRows() > 0, "Results holds no row after the click"
    'The three settings are back
        TEST_Harness.AssertTrue "click-run-restores-state", StateRestored(), _
            "The application state differs after the click"
    'Put the application state back
        RestoreWorkbook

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseClickValidateButton()

'
'------------------------------------------------------------------------------
'                    CLICK THE VALIDATE INPUTS BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   The click of btn_ValidateInputs on Transactions empties Results and
'   writes the findings to Checks. 2 assertions.
'
' WHY THIS EXISTS
'   The validation runs the checks only and withdraws the other outputs; the
'   shape has to reach ValidateInputs through its assigned macro.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine so that Results holds rows, clicks the shape in silent
'   mode and compares Results and the first row of Checks.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent and gSilent; ClickButton, RequireButton,
'   ResultsRows, ChecksHasRow; TEST_Harness.
'
' NOTES
'   The inputs of the template hold findings, so Checks has a first row.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseClickValidateButton"

    Dim Sheet           As Object   'Transactions
    Dim Button          As Object   'The shape

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case with a filled Results
        TEST_Harness.BeginCase "click-validate-button"
        M_Main.RunSFT_Silent
        StartState xlCalculationAutomatic, True, True
    'Find the shape, then click it
        Set Sheet = FindSheet("Transactions")
        Set Button = RequireButton(Sheet, "btn_ValidateInputs", GROUP_NAME, PROC_NAME)
        M_Main.gSilent = True
        ClickButton Sheet, Button
        M_Main.gSilent = False
    'Results holds no row
        TEST_Harness.AssertTrue "click-validate-clears-results", ResultsRows() = 0, "Results still holds a row"
    'Checks lists the findings
        TEST_Harness.AssertTrue "click-validate-fills-checks", ChecksHasRow(), "Checks holds no row after the click"
    'Put the application state back
        RestoreWorkbook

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseClickClearButton()

'
'------------------------------------------------------------------------------
'                    CLICK THE CLEAR OUTPUTS BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   The click of btn_ClearOutputs on NettingSets empties Results. 1 assertion.
'
' WHY THIS EXISTS
'   The shape of a sheet that is not an output sheet has to reach
'   ClearOutputs through its assigned macro.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the engine so that Results holds rows, clicks the shape in silent
'   mode and compares Results.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back.
'
' DEPENDENCIES
'   M_Main.RunSFT_Silent and gSilent; ClickButton, RequireButton,
'   ResultsRows; TEST_Harness.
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
    Const PROC_NAME     As String = "TEST_Buttons.CaseClickClearButton"

    Dim Sheet           As Object   'NettingSets
    Dim Button          As Object   'The shape

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case with a filled Results
        TEST_Harness.BeginCase "click-clear-button"
        M_Main.RunSFT_Silent
        StartState xlCalculationAutomatic, True, True
    'Find the shape, then click it
        Set Sheet = FindSheet("NettingSets")
        Set Button = RequireButton(Sheet, "btn_ClearOutputs", GROUP_NAME, PROC_NAME)
        M_Main.gSilent = True
        ClickButton Sheet, Button
        M_Main.gSilent = False
    'Results holds no row
        TEST_Harness.AssertTrue "click-clear-empties-results", ResultsRows() = 0, "Results still holds a row"
    'Put the application state back
        RestoreWorkbook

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseClickHelpButton()

'
'------------------------------------------------------------------------------
'                    CLICK THE HELP BUTTON OF EVERY SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   The click of btn_Help raises no error on any of the 18 sheets, and the
'   sheet that was active at the start is active again. 2 assertions.
'
' WHY THIS EXISTS
'   ShowSheetHelp reads the active sheet's code name, so each sheet must be
'   active when its button is clicked, as it is for a user.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Activates each sheet, clicks its Help shape in silent mode, so that the
'   text goes to the Immediate window, and collects the sheets whose click
'   raised an error. Then compares the active sheet with the one the suite
'   started on.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent mode,
'   the application state and the active sheet are put back. An error of a
'   click is collected, not raised.
'
' DEPENDENCIES
'   M_Main.gSilent; FindSheet, FindButton; TEST_Harness.
'
' NOTES
'   ShowSheetHelp reports its own errors through Notify, so a sheet without a
'   help text shows the text "There is no help for this sheet yet."; the
'   texts themselves are checked by tools/test_sheet_help.py.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseClickHelpButton"

    Dim SheetName       As Variant  'Each sheet name
    Dim Sheet           As Object   'The sheet
    Dim Button          As Object   'Its Help shape
    Dim Failed          As String   'Sheets whose click raised an error

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "click-help-button"
        M_Main.gSilent = True
    'Click the Help shape of each sheet
        For Each SheetName In VBA.Split(HELP_SHEETS, ",")
            Set Sheet = FindSheet(VBA.CStr(SheetName))
            Set Button = RequireButton(Sheet, HELP_BUTTON, vbNullString, PROC_NAME)
            On Error Resume Next
            ClickButton Sheet, Button
            If Err.Number <> 0 Then
                Failed = Failed & SheetName & " (error " & Err.Number & ": " & Err.Description & "); "
                Err.Clear
            End If
            On Error GoTo CaseFailed
        Next SheetName
        M_Main.gSilent = False
    'No click raised an error
        TEST_Harness.AssertEqualText "click-help-raises-nothing", vbNullString, Failed
    'Go back to the sheet the suite started on, which is active again
        RestoreWorkbook
        TEST_Harness.AssertTrue "click-help-restores-active-sheet", ActiveSheet.Name = mStartSheet.Name, _
            "The active sheet is " & ActiveSheet.Name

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CasePressFeedback()

'
'------------------------------------------------------------------------------
'                     CHECK THE PRESS OF THE BUTTONS
'------------------------------------------------------------------------------
' PURPOSE
'   A pressed button moves 2 pixels down and to the right and changes colour,
'   and goes back to its place and colour when it is released. 3 assertions.
'
' WHY THIS EXISTS
'   The press is what shows the user that a click was taken; it is drawn by
'   changing the shape, which only Excel can show.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Presses Help and the three commands of Results one after the other with
'   M_Main.PressShape, compares each with its place and colour before the
'   press, releases it with M_Main.ReleaseShape and compares it again. The
'   lists name the shapes that failed; an empty list passes.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then a pressed
'   shape, silent mode, the application state and the active sheet are put
'   back.
'
' DEPENDENCIES
'   M_Main.PressShape and ReleaseShape; FindSheet, RequireButton;
'   TEST_Harness.
'
' NOTES
'   The click itself is not simulated here: M_Main.PressFeedback does nothing
'   unless the macro was started by a shape, which Application.Run is not.
'   Only the look of a press is checked, not its timing.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CasePressFeedback"

    Dim Sheet           As Object   'Results
    Dim ButtonName      As Variant  'Each shape name
    Dim GroupOf         As String   'Group of the shape, empty for Help
    Dim Button          As Object   'The shape
    Dim StartLeft       As Double   'Left before the press
    Dim StartTop        As Double   'Top before the press
    Dim StartFill       As Long     'Fill colour before the press
    Dim NotMoved        As String   'Shapes that did not move by the offset
    Dim NotColoured     As String   'Shapes whose colour did not change
    Dim NotRestored     As String   'Shapes that did not go back

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "press-feedback"
        Set Sheet = FindSheet("Results")
    'Press, look at and release each shape
        For Each ButtonName In VBA.Split(HELP_BUTTON & "," & COMMAND_BUTTONS, ",")
            GroupOf = vbNullString
            If VBA.StrComp(VBA.CStr(ButtonName), HELP_BUTTON, vbBinaryCompare) <> 0 Then GroupOf = GROUP_NAME
            Set Button = RequireButton(Sheet, VBA.CStr(ButtonName), GroupOf, PROC_NAME)
            StartLeft = Button.Left
            StartTop = Button.Top
            StartFill = Button.Fill.ForeColor.RGB
            M_Main.PressShape Button
            If VBA.Abs(Button.Left - StartLeft - PRESS_OFFSET_POINTS) > PRESS_TOLERANCE_POINTS Or _
                VBA.Abs(Button.Top - StartTop - PRESS_OFFSET_POINTS) > PRESS_TOLERANCE_POINTS Then
                NotMoved = NotMoved & ButtonName & " (" & Button.Left - StartLeft & ", " & Button.Top - StartTop & "); "
            End If
            If Button.Fill.ForeColor.RGB = StartFill Then NotColoured = NotColoured & ButtonName & "; "
            M_Main.ReleaseShape
            If VBA.Abs(Button.Left - StartLeft) > PRESS_TOLERANCE_POINTS Or _
                VBA.Abs(Button.Top - StartTop) > PRESS_TOLERANCE_POINTS Or _
                Button.Fill.ForeColor.RGB <> StartFill Then
                NotRestored = NotRestored & ButtonName & "; "
            End If
        Next ButtonName
    'Each shape moved down and to the right by the offset
        TEST_Harness.AssertEqualText "press-moves-down-right", vbNullString, NotMoved
    'Each shape changed colour
        TEST_Harness.AssertEqualText "press-changes-colour", vbNullString, NotColoured
    'Each shape went back to its place and colour
        TEST_Harness.AssertEqualText "release-restores-shape", vbNullString, NotRestored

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
    'Put the shape, silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseNavigationBar()

'
'------------------------------------------------------------------------------
'                  CLICK THE TRIANGLES OF THE NAVIGATION BAR
'------------------------------------------------------------------------------
' PURPOSE
'   Every sheet has the four shapes of the navigation bar, both triangles run
'   ToggleNavigationBar, the triangle that hides the bar hides column A and
'   every shape of the bar on every sheet, and the one that shows it shows
'   them again. 4 assertions.
'
' WHY THIS EXISTS
'   tools/navigation_bar.py draws the bar as XML; only Excel can show that
'   the triangles keep their macro after the import and that hiding column A
'   and the shapes works on the protected sheets.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the shapes and the macros of the two triangles on every sheet.
'   Then clicks the hide triangle of the first sheet, in silent mode with that
'   sheet active, and lists the sheets whose column A or shapes are not in the
'   state of a hidden bar; then clicks the show triangle and lists the sheets
'   that are not in the state of a shown bar. The bar is shown again whatever
'   happened.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then the bar is
'   shown again, silent mode, the application state and the active sheet are
'   put back.
'
' DEPENDENCIES
'   M_Main.gSilent, NavigationBarShown, ToggleNavigationBar; FindSheet,
'   FindButton, RequireButton, BoundHere, MacroOf, ClickButton, BarMissing,
'   BarProblems; TEST_Harness.
'
' NOTES
'   Both clicks run the macro by name, as the other cases do.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseNavigationBar"

    Dim SheetName       As Variant  'Each sheet name
    Dim Sheet           As Object   'The first sheet
    Dim Missing         As String   'Sheets without a shape of the bar
    Dim WrongMacro      As String   'Triangles without the toggle macro

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "navigation-bar"
    'Every sheet has the four shapes, and its triangles run the toggle
        For Each SheetName In VBA.Split(HELP_SHEETS, ",")
            Missing = Missing & BarMissing(FindSheet(VBA.CStr(SheetName)))
            If Not TriangleRunsToggle(FindSheet(VBA.CStr(SheetName)), NAV_TOGGLE_HIDE) Or _
                Not TriangleRunsToggle(FindSheet(VBA.CStr(SheetName)), NAV_TOGGLE_SHOW) Then
                WrongMacro = WrongMacro & SheetName & "; "
            End If
        Next SheetName
        TEST_Harness.AssertEqualText "navigation-bar-on-every-sheet", vbNullString, Missing
        TEST_Harness.AssertEqualText "triangles-run-the-toggle", vbNullString, WrongMacro
    'Hide the bar with the triangle of the first sheet
        Set Sheet = FindSheet(VBA.Left$(VBA.CStr(HELP_SHEETS), VBA.InStr(1, HELP_SHEETS, ",", vbBinaryCompare) - 1))
        M_Main.gSilent = True
        ClickButton Sheet, RequireButton(Sheet, NAV_TOGGLE_HIDE, vbNullString, PROC_NAME)
        TEST_Harness.AssertEqualText "click-hide-hides-the-bar", vbNullString, BarProblems(False)
    'Show it again with the other triangle, which was shown by the hide
        ClickButton Sheet, RequireButton(Sheet, NAV_TOGGLE_SHOW, vbNullString, PROC_NAME)
        TEST_Harness.AssertEqualText "click-show-shows-the-bar", vbNullString, BarProblems(True)
    'Put the workbook back
        RestoreWorkbook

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
    'Show the bar, put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

Private Sub CaseRibbon()

'
'------------------------------------------------------------------------------
'                        CHECK THE MAPS OF THE RIBBON
'------------------------------------------------------------------------------
' PURPOSE
'   Every Go to control of the K-SFTs Ribbon tab maps to the code name of a
'   sheet of this workbook, and every command control maps to the macro of
'   the sheet buttons it stands for. 2 assertions.
'
' WHY THIS EXISTS
'   tools/test_ribbon_contract.py checks the Ribbon source against the maps
'   of M_Ribbon without Excel; only Excel can show that the code names of
'   the imported workbook are the ones the maps give. Excel does not let VBA
'   read the Ribbon itself, so that the tab appears and that a click runs
'   its command are looked at by hand, in the Excel run.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lists the Go to controls whose code name is no sheet of this workbook,
'   and compares the macros of the command controls with the expected ones.
'
' ERROR POLICY
'   An unexpected error is recorded as an error of the case, then silent
'   mode, the application state and the active sheet are put back.
'
' DEPENDENCIES
'   M_Ribbon.RibbonSheet, RibbonMacro; HasCodeName; TEST_Harness.
'
' NOTES
'   The control lists are constants of this module; the static tests check
'   that they are the controls of src/workbook/customUI14.xml.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Buttons.CaseRibbon"

    Dim ControlId       As Variant  'Each control of the lists
    Dim Unknown         As String   'Go to controls whose sheet this workbook lacks
    Dim Mapped          As String   'Macros of the command controls, each followed by a comma

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error as an error of the case
        On Error GoTo CaseFailed

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Start the case
        TEST_Harness.BeginCase "ribbon"
    'Every Go to control opens a sheet of this workbook
        For Each ControlId In VBA.Split(RIBBON_GO_CONTROLS, ",")
            If Not HasCodeName(M_Ribbon.RibbonSheet(VBA.CStr(ControlId))) Then
                Unknown = Unknown & ControlId & "; "
            End If
        Next ControlId
        TEST_Harness.AssertEqualText "ribbon-go-to-controls-open-a-sheet", vbNullString, Unknown
    'Every command control runs the macro of its sheet button
        For Each ControlId In VBA.Split(RIBBON_COMMAND_CONTROLS, ",")
            Mapped = Mapped & M_Ribbon.RibbonMacro(VBA.CStr(ControlId)) & ","
        Next ControlId
        TEST_Harness.AssertEqualText "ribbon-commands-run-the-button-macros", RIBBON_COMMAND_MACROS & ",", Mapped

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
    'Put silent mode, the application state and the sheet back, ignoring a failure
        On Error Resume Next
        RestoreWorkbook

End Sub

'
'------------------------------------------------------------------------------
'
'                                    HELPERS
'
'------------------------------------------------------------------------------
'

Private Function HasCodeName( _
    ByVal CodeName As String) _
    As Boolean

'
'------------------------------------------------------------------------------
'                 TELL WHETHER A SHEET HAS A CODE NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a worksheet of this workbook has the code name, which is
'   how M_Ribbon finds the sheet of a Go to control.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet           As Object   'Each worksheet of this workbook

'------------------------------------------------------------------------------
' LOOK
'------------------------------------------------------------------------------
    'An empty code name is no sheet
        If VBA.LenB(CodeName) = 0 Then Exit Function
    'Compare with the code name of each worksheet
        For Each Sheet In ThisWorkbook.Worksheets
            If VBA.StrComp(Sheet.CodeName, CodeName, vbTextCompare) = 0 Then
                HasCodeName = True
                Exit Function
            End If
        Next Sheet

End Function

Private Function BarMissing( _
    ByVal Sheet As Object) _
    As String

'
'------------------------------------------------------------------------------
'                  LIST THE SHAPES OF THE BAR A SHEET LACKS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the name of the sheet and of each shape of the navigation bar it
'   lacks, or an empty text when it has them all.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ShapeName       As Variant  'Each shape of the bar

'------------------------------------------------------------------------------
' LOOK
'------------------------------------------------------------------------------
    'Name each shape the sheet lacks
        For Each ShapeName In VBA.Split(NAV_SHAPES, ",")
            If FindButton(Sheet, VBA.CStr(ShapeName), vbNullString) Is Nothing Then
                BarMissing = BarMissing & Sheet.Name & "/" & ShapeName & "; "
            End If
        Next ShapeName

End Function

Private Function TriangleRunsToggle( _
    ByVal Sheet As Object, _
    ByVal ShapeName As String) _
    As Boolean

'
'------------------------------------------------------------------------------
'                 TELL WHETHER A TRIANGLE RUNS THE TOGGLE
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the triangle exists, runs ToggleNavigationBar and is bound to
' this workbook.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Triangle        As Object   'The triangle

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'A missing triangle does not run the toggle
        Set Triangle = FindButton(Sheet, ShapeName, vbNullString)
        If Triangle Is Nothing Then Exit Function
    'The macro is the toggle's and belongs to this workbook
        TriangleRunsToggle = (MacroOf(Triangle) = NAV_TOGGLE_MACRO) And BoundHere(Triangle)

End Function

Private Function BarProblems( _
    ByVal Shown As Boolean) _
    As String

'
'------------------------------------------------------------------------------
'               LIST THE SHEETS NOT IN THE STATE OF THE BAR
'------------------------------------------------------------------------------
' PURPOSE
'   Return the sheets whose column A or shapes of the navigation bar are not
'   in the state of a shown bar (Shown True) or of a hidden one (Shown
'   False), or an empty text when every sheet is.
'
' BEHAVIOR
'   A shown bar has column A visible, both blocks and the hide triangle
'   visible and the show triangle invisible; a hidden one the opposite.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetName       As Variant  'Each sheet name
    Dim Sheet           As Object   'The sheet
    Dim InState         As Boolean  'True while the sheet is in the state

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Check column A and the four shapes of each sheet
        For Each SheetName In VBA.Split(HELP_SHEETS, ",")
            Set Sheet = FindSheet(VBA.CStr(SheetName))
            InState = (Sheet.Columns(1).Hidden = Not Shown)
            InState = InState And (Sheet.Shapes("NavBarTop").Visible = Shown)
            InState = InState And (Sheet.Shapes("NavBar").Visible = Shown)
            InState = InState And (Sheet.Shapes(NAV_TOGGLE_HIDE).Visible = Shown)
            InState = InState And (Sheet.Shapes(NAV_TOGGLE_SHOW).Visible = Not Shown)
            If Not InState Then BarProblems = BarProblems & SheetName & "; "
        Next SheetName

End Function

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
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SET
'------------------------------------------------------------------------------
    'Set the three settings
        Application.Calculation = StartCalculation
        Application.EnableEvents = StartEvents
        Application.ScreenUpdating = StartScreen

End Sub

Private Sub RestoreWorkbook()

'
'------------------------------------------------------------------------------
'                  PUT SILENT MODE, THE STATE AND THE SHEET BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Switch silent mode off, set calculation mode, events and screen updating
'   to their values when the suite started and activate the sheet that was
'   active then.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'A shape left pressed goes back; messages go to message boxes again
        M_Main.ReleaseShape
        M_Main.gSilent = False
    'A navigation bar left hidden is shown again
        If Not M_Main.NavigationBarShown() Then M_Main.ToggleNavigationBar
    'Set the three settings
        Application.Calculation = mStartCalculation
        Application.EnableEvents = mStartEvents
        Application.ScreenUpdating = mStartScreen
    'Activate the sheet of the start
        mStartSheet.Activate

End Sub

Private Function StateRestored() As Boolean

'
'------------------------------------------------------------------------------
'                TELL WHETHER THE STATE IS AUTOMATIC AND ON
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether calculation is automatic and events and screen updating are
'   on, the state a case starts the clicks from.
'
' RETURNS
'   True when all three are as StartState sets them.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Compare the three settings
        StateRestored = (Application.Calculation = xlCalculationAutomatic) And _
            Application.EnableEvents And Application.ScreenUpdating

End Function

Private Function FindSheet( _
    ByVal SheetName As String) _
    As Object
'
'------------------------------------------------------------------------------
'                         FIND A SHEET BY ITS TAB NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Return the sheet of the workbook with this tab name, or Nothing.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'A missing sheet is not an error here
        On Error Resume Next
        Set FindSheet = ThisWorkbook.Worksheets(SheetName)
        On Error GoTo 0

End Function

Private Function FindButton( _
    ByVal Sheet As Object, _
    ByVal ButtonName As String, _
    ByVal GroupName As String) _
    As Object
'
'------------------------------------------------------------------------------
'                         FIND A SHAPE OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Return the shape ButtonName of the sheet, or of its group GroupName when
'   one is given; Nothing when there is none.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'A missing shape is not an error here
        On Error Resume Next
        If VBA.LenB(GroupName) = 0 Then
            Set FindButton = Sheet.Shapes(ButtonName)
        Else
            Set FindButton = Sheet.Shapes(GroupName).GroupItems(ButtonName)
        End If
        On Error GoTo 0

End Function

Private Function RequireButton( _
    ByVal Sheet As Object, _
    ByVal ButtonName As String, _
    ByVal GroupName As String, _
    ByVal Source As String) _
    As Object
'
'------------------------------------------------------------------------------
'                        FIND A SHAPE THE CASE NEEDS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the shape like FindButton, or raise an error naming the sheet and
'   the shape when there is none.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_BUTTON_MISSING, which the case records.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Look for the shape
        If Not Sheet Is Nothing Then
            Set RequireButton = FindButton(Sheet, ButtonName, GroupName)
        End If
    'Raise when it is not there
        If RequireButton Is Nothing Then
            Err.Raise vbObjectError + ERR_BUTTON_MISSING, Source, "The shape " & ButtonName & " was not found"
        End If

End Function

Private Function MacroOf( _
    ByVal Button As Object) _
    As String
'
'------------------------------------------------------------------------------
'                     GIVE THE MACRO NAME OF A SHAPE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the name of the macro assigned to a shape, without the workbook
'   or module that Excel puts in front of it.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'The text after the last "!" or "."
        MacroOf = Button.OnAction
        MacroOf = VBA.Mid$(MacroOf, VBA.InStrRev(MacroOf, "!", -1, vbBinaryCompare) + 1)
        MacroOf = VBA.Mid$(MacroOf, VBA.InStrRev(MacroOf, ".", -1, vbBinaryCompare) + 1)

End Function

Private Function BoundHere( _
    ByVal Button As Object) _
    As Boolean
'
'------------------------------------------------------------------------------
'               TELL WHETHER A SHAPE RUNS A MACRO OF THIS WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the macro assigned to a shape belongs to this workbook: a
'   plain name, the "[0]!" that Excel writes for this workbook, or the name of
'   this workbook in front of the macro.
'
' WHY THIS EXISTS
'   MacroOf drops whatever stands in front of the macro name, so a shape
'   still tied to another workbook (an older build, an add-in) would be
'   accepted, and its click would run another macro or fail. Clicks run the
'   macro by its name in this workbook, so they are only a faithful
'   simulation for a shape that passes this test.
'
' RETURNS
'   True when the macro is a macro of this workbook.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Action          As String   'Macro assigned to the shape
    Dim Position        As Long     'Position of the "!" in front of the macro name
    Dim Target          As String   'What stands in front of the "!", without the quotes around it

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'A plain name is this workbook's
        Action = Button.OnAction
        Position = VBA.InStrRev(Action, "!", -1, vbBinaryCompare)
        If Position = 0 Then
            BoundHere = True
        Else
            'A qualified one is this workbook's when it is "[0]" or this workbook's name
                Target = VBA.Left$(Action, Position - 1)
                If VBA.Len(Target) >= 2 Then
                    If VBA.Left$(Target, 1) = "'" And VBA.Right$(Target, 1) = "'" Then
                        'Only the quotes around the name come off; a doubled apostrophe inside it is one
                        Target = VBA.Replace(VBA.Mid$(Target, 2, VBA.Len(Target) - 2), "''", "'", _
                            1, -1, vbBinaryCompare)
                    End If
                End If
                BoundHere = (Target = "[0]") Or (VBA.StrComp(Target, ThisWorkbook.Name, vbTextCompare) = 0)
        End If

End Function

Private Function ProcedureOf( _
    ByVal Button As Object) _
    As String
'
'------------------------------------------------------------------------------
'               GIVE THE PROCEDURE ASSIGNED TO A SHAPE, WITH ITS MODULE
'------------------------------------------------------------------------------
' PURPOSE
'   Return what Excel runs when the shape is clicked, without the workbook
'   that stands in front of it: the macro name, with its module when the
'   assignment names one ("RunSFT" or "M_Main.RunSFT").
'
' WHY THIS EXISTS
'   A click runs the assignment as it is. Running only the macro name would
'   pass a shape assigned to a module that does not exist (MissingModule.RunSFT)
'   although its click fails in Excel.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'The text after the "!" in front of the procedure, module included
        ProcedureOf = Button.OnAction
        ProcedureOf = VBA.Mid$(ProcedureOf, VBA.InStrRev(ProcedureOf, "!", -1, vbBinaryCompare) + 1)

End Function

Private Function AtHelpPlace( _
    ByVal Button As Object) _
    As Boolean
'
'------------------------------------------------------------------------------
'                    TELL WHETHER HELP IS AT ITS FIXED PLACE
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the shape is within the tolerance of the fixed place of Help.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Both edges are within the tolerance
        AtHelpPlace = (VBA.Abs(Button.Left - HELP_LEFT_POINTS) <= PLACE_TOLERANCE_POINTS) And _
            (VBA.Abs(Button.Top - HELP_TOP_POINTS) <= PLACE_TOLERANCE_POINTS)

End Function

Private Sub ClickButton( _
    ByVal Sheet As Object, _
    ByVal Button As Object)
'
'------------------------------------------------------------------------------
'                         CLICK A SHAPE AS A USER DOES
'------------------------------------------------------------------------------
' PURPOSE
'   Run the macro assigned to a shape with its sheet active, which is what
'   the click of the shape does.
'
' WHY THIS EXISTS
'   The macros of the buttons read the active sheet (ShowSheetHelp) or the
'   workbook; none reads Application.Caller, which Application.Run does not
'   set. The mouse is not simulated. OnAction of a shape of the template reads
'   "[0]!Macro", where [0] is this workbook for a click; Application.Run takes
'   it for a workbook "0.xlsx", so the macro is run by its name, qualified
'   with the name of this workbook, after BoundHere has shown that the shape
'   points at this workbook. The module named by the assignment, if any, is
'   kept, so that a shape assigned to a module that does not exist fails here
'   as its click fails in Excel.
'
' ERROR POLICY
'   An error of the macro propagates to the case; so does the error of a
'   shape bound to another workbook.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLICK
'------------------------------------------------------------------------------
    'The sheet of the shape is the active one, as it is for a click
        Sheet.Activate
    'Refuse a macro of another workbook: its click would not run what is run here
        If Not BoundHere(Button) Then
            Err.Raise vbObjectError + ERR_BUTTON_MISSING, "TEST_Buttons.ClickButton", _
                "The macro of the shape is bound to another workbook: " & Button.OnAction
        End If
    'Run the assigned macro by name, in this workbook
        Application.Run "'" & VBA.Replace(ThisWorkbook.Name, "'", "''", 1, -1, vbBinaryCompare) & "'!" & _
            ProcedureOf(Button)

End Sub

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
'   2026-12-06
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

Private Function ChecksHasRow() As Boolean

'
'------------------------------------------------------------------------------
'                        TELL WHETHER CHECKS HOLDS A ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the first row under the header of Checks holds something.
'
' RETURNS
'   True when the cell under the first header cell is not empty.
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Look at the cell under the first header cell
        ChecksHasRow = VBA.LenB(VBA.CStr(ThisWorkbook.Names(NAME_CHECKS).RefersToRange.Offset(1, 0).Value)) > 0

End Function
