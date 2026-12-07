Attribute VB_Name = "M_Ribbon"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_Ribbon
'------------------------------------------------------------------------------
' PURPOSE
'   Answer the callbacks of the workbook's K-SFTs Ribbon tab (#342): run the
'   existing M_Main macro of a command and activate the sheet of a Go to
'   entry.
'
' WHY THIS EXISTS
'   The tab is defined in src/workbook/customUI14.xml, which names its
'   callbacks and holds no logic. Excel calls them by name, so they must be
'   public procedures of a standard module. They only choose what to run:
'   every command keeps the protection, the busy guard and the error
'   handling of its M_Main macro.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Manages:
'     - RibbonAction: run the macro mapped to a command control
'     - RibbonGoTo: activate the sheet mapped to a Go to control, found by
'       its code name, so that a renamed sheet tab cannot break the entry
'     - RibbonMacro and RibbonSheet: the two maps, as pure functions
'
' ERROR POLICY
'   No callback raises to Excel: Excel would show its own error and stop
'   calling the callback. A failure is reported in a message box, and
'   nothing else changes.
'
' DEPENDENCIES
'   M_Main for every command. IRibbonControl comes from the Microsoft
'   Office Object Library, one of the default references of a workbook.
'
' NOTES
'   The contract is docs/RIBBON.md; tools/test_ribbon_contract.py checks
'   that the XML, the contract and the two maps agree. IRibbonControl
'   cannot be created from VBA, so the maps are pure functions that
'   TEST_Buttons can call. The Ribbon exists only in the macro-enabled
'   workbook; the navigation bar of the sheets needs no macro.
'
' PUBLIC SURFACE
'   RibbonAction, RibbonGoTo: the callbacks the Ribbon source names.
'   RibbonMacro, RibbonSheet: the maps behind them.
'   These are a host-only surface like the M_Main macros: they are not
'   listed in docs/PUBLIC_API.txt, which lists src/modules only.
'
' COMPATIBILITY
'   Excel VBA.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-06
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Title of every message box
    Private Const MSG_TITLE             As String = "K-SFTs"    'The project name


Public Sub RibbonAction( _
    ByVal Control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                      RUN THE MACRO OF A COMMAND CONTROL
'------------------------------------------------------------------------------
' PURPOSE
'   Run the M_Main macro mapped to a command control of the K-SFTs tab.
'
' WHY THIS EXISTS
'   The Ribbon reaches the existing macros and holds no business logic:
'   each macro keeps its protection, busy guard, error handling and
'   messages.
'
' INPUTS
'   Control
'     The control Excel passes to the onAction callback
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Finds the macro mapped to the control (RibbonMacro)
'   - Calls it by name, one Case per macro, so that the compiler checks
'     every call and tools/test_ribbon_contract.py can read the calls
'
' ERROR POLICY
'   The macros report their own outcome. A control mapped to no macro is
'   reported in a message box, and nothing runs. Never raises to Excel.
'
' DEPENDENCIES
'   RibbonMacro; the M_Main macros of the command table of docs/RIBBON.md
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
    Dim Macro               As String       'The macro mapped to the control

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any error in a message box, never to Excel
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN THE MACRO
'------------------------------------------------------------------------------
    'Find the macro mapped to the control
        Macro = RibbonMacro(Control.Id)
    'Call it by name
        Select Case Macro
            Case "RunSFT"
                M_Main.RunSFT
            Case "ValidateInputs"
                M_Main.ValidateInputs
            Case "ClearOutputs"
                M_Main.ClearOutputs
            Case "LoadBankNettingSets"
                M_Main.LoadBankNettingSets
            Case "LoadBankTransactions"
                M_Main.LoadBankTransactions
            Case "ClearBankNettingSets"
                M_Main.ClearBankNettingSets
            Case "ClearBankTransactions"
                M_Main.ClearBankTransactions
            Case "ToggleNavigationBar"
                M_Main.ToggleNavigationBar
            Case "ShowSheetHelp"
                M_Main.ShowSheetHelp
            Case Else
                VBA.MsgBox "The Ribbon control " & Control.Id & " runs no command.", vbExclamation, MSG_TITLE
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure in a message box
        VBA.MsgBox "The Ribbon command could not be run: " & Err.Description, vbExclamation, MSG_TITLE

End Sub


Public Sub RibbonGoTo( _
    ByVal Control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                       ACTIVATE THE SHEET OF AN ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Activate the sheet of this workbook whose code name RibbonSheet maps to
'   a Go to control.
'
' WHY THIS EXISTS
'   The sheets are found by code name, so that a renamed sheet tab cannot
'   break an entry.
'
' INPUTS
'   Control
'     The control Excel passes to the onAction callback
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Finds the code name of the control (RibbonSheet)
'   - Looks for that sheet among the worksheets of this workbook and
'     activates it
'
' ERROR POLICY
'   A sheet this workbook does not have, or one that cannot be activated,
'   is reported in a message box, and nothing changes. Never raises to
'   Excel; another workbook is never touched.
'
' DEPENDENCIES
'   RibbonSheet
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
    Dim Target              As String       'Code name of the sheet
    Dim Sheet               As Worksheet    'A worksheet of this workbook
    Dim Found               As Worksheet    'The worksheet with that code name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any error in a message box, never to Excel
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' FIND THE SHEET
'------------------------------------------------------------------------------
    'The code name of the entry
        Target = RibbonSheet(Control.Id)
    'The worksheet of this workbook that has it
        If VBA.LenB(Target) > 0 Then
            For Each Sheet In ThisWorkbook.Worksheets
                If VBA.StrComp(Sheet.CodeName, Target, vbTextCompare) = 0 Then
                    Set Found = Sheet
                    Exit For
                End If
            Next Sheet
        End If

'------------------------------------------------------------------------------
' ACTIVATE THE SHEET
'------------------------------------------------------------------------------
    'Report an entry that has no sheet; otherwise go to the sheet
        If Found Is Nothing Then
            VBA.MsgBox "This workbook has no sheet for the Ribbon entry " & Control.Id & ".", _
                vbExclamation, MSG_TITLE
        Else
            Found.Activate
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure in a message box
        VBA.MsgBox "The sheet could not be opened: " & Err.Description, vbExclamation, MSG_TITLE

End Sub


Public Function RibbonMacro( _
    ByVal ControlId As String) _
    As String

'
'------------------------------------------------------------------------------
'                        FIND THE MACRO OF A COMMAND
'------------------------------------------------------------------------------
' PURPOSE
'   Give the M_Main macro of a command control, as the command table of
'   docs/RIBBON.md gives it.
'
' WHY THIS EXISTS
'   RibbonAction runs it, and tests check it: IRibbonControl cannot be
'   created from VBA, so the map is a pure function.
'   tools/test_ribbon_contract.py checks it against the contract.
'
' INPUTS
'   ControlId
'     The id of a control of src/workbook/customUI14.xml
'
' RETURNS
'   The name of the macro; an empty string for any other control.
'
' BEHAVIOR
'   One Case per macro, with the controls that run it, in the order of the
'   command table.
'
' ERROR POLICY
'   None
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
' MAP THE CONTROL
'------------------------------------------------------------------------------
    'The macro of each command control; none for any other control
        Select Case ControlId
            Case "sfRun", "sfRunMenuRun"
                RibbonMacro = "RunSFT"
            Case "sfValidateInputs"
                RibbonMacro = "ValidateInputs"
            Case "sfClearOutputs"
                RibbonMacro = "ClearOutputs"
            Case "sfImportBankNettingSets"
                RibbonMacro = "LoadBankNettingSets"
            Case "sfImportBankTransactions"
                RibbonMacro = "LoadBankTransactions"
            Case "sfClearBankNettingSets"
                RibbonMacro = "ClearBankNettingSets"
            Case "sfClearBankTransactions"
                RibbonMacro = "ClearBankTransactions"
            Case "sfNavigationBar"
                RibbonMacro = "ToggleNavigationBar"
            Case "sfHelp"
                RibbonMacro = "ShowSheetHelp"
            Case Else
                RibbonMacro = VBA.vbNullString
        End Select

End Function


Public Function RibbonSheet( _
    ByVal ControlId As String) _
    As String

'
'------------------------------------------------------------------------------
'                       FIND THE SHEET OF A GO TO ENTRY
'------------------------------------------------------------------------------
' PURPOSE
'   Give the code name of the sheet a Go to control opens, as the
'   navigation table of docs/RIBBON.md gives it.
'
' WHY THIS EXISTS
'   RibbonGoTo uses it, and tests check it, as for RibbonMacro.
'   tools/test_ribbon_contract.py checks it against the contract and the
'   sheets of the template.
'
' INPUTS
'   ControlId
'     The id of a control of src/workbook/customUI14.xml
'
' RETURNS
'   The code name of the sheet; an empty string for any other control.
'
' BEHAVIOR
'   One Case per sheet, with the controls that open it: the Dashboard
'   button, the Go to button and the two Help entries share the sheets of
'   their menu entries.
'
' ERROR POLICY
'   None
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
' MAP THE CONTROL
'------------------------------------------------------------------------------
    'The code name of the sheet of each Go to control; none for any other control
        Select Case ControlId
            Case "sfGo", "sfGoHome"
                RibbonSheet = "shHome"
            Case "sfDashboard", "sfGoDashboard"
                RibbonSheet = "shDashboard"
            Case "sfHelpReadme", "sfGoREADME"
                RibbonSheet = "shReadme"
            Case "sfHelpChecks", "sfGoChecks"
                RibbonSheet = "shChecks"
            Case "sfGoParams"
                RibbonSheet = "shParams"
            Case "sfGoNettingSets"
                RibbonSheet = "shNettingSets"
            Case "sfGoTransactions"
                RibbonSheet = "shTransactions"
            Case "sfGoResults"
                RibbonSheet = "shResults"
            Case "sfGoPositions"
                RibbonSheet = "shPositions"
            Case "sfGoLegCalc"
                RibbonSheet = "shLegCalc"
            Case "sfGoBankNettingSets"
                RibbonSheet = "shBankNettingSets"
            Case "sfGoReconciliation"
                RibbonSheet = "shReconciliation"
            Case "sfGoBankTransactions"
                RibbonSheet = "shBankTransactions"
            Case "sfGoTransactionReconciliation"
                RibbonSheet = "shTransactionReconciliation"
            Case "sfGoReconSummary"
                RibbonSheet = "shReconSummary"
            Case "sfGoTestCatalogue"
                RibbonSheet = "shTestCatalogue"
            Case "sfGoFormulaTest"
                RibbonSheet = "shFormulaTest"
            Case "sfGoBaselvsCRR"
                RibbonSheet = "shBaselVsCRR"
            Case Else
                RibbonSheet = VBA.vbNullString
        End Select

End Function
