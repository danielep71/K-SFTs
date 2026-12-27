Attribute VB_Name = "M_Engine"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_Engine
'------------------------------------------------------------------------------
' PURPOSE
'   Run the engine on the workbook: check the layout of its sheets, read the
'   parameters, the Params tables and the input sheets into arrays for the
'   core, and write the rows the core builds to the output sheets.
'
' WHY THIS EXISTS
'   The core (CORE_Engine) calculates on arrays and never touches a sheet,
'   as the repository structure requires of src/core; every read and write
'   of the engine is here (#249).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Calculate runs the engine once and is the entry point of M_Main
'   - ValidateSchema and its helpers check the sheets, headers and names
'   - ParamValues, ReadNamedTable and ReadInputBlock read the inputs
'   - The Write procedures write the outputs and the run summary
'   - FxSourceText and FxTableFingerprint tell where the FX rates come from
'
' ERROR POLICY
'   Calculate withdraws the outputs and raises after a failure; see its
'   header. FxSourceText and FxTableFingerprint never raise.
'
' DEPENDENCIES
'   CORE_Engine for the run state, the loads, the calculation and the rows
'   of the outputs; M_Sheets for the sheet helpers; CORE_Config for the
'   sheet names, layout constants and workbook names; CORE_Util for the
'   conversions and TextHash.
'
' NOTES
'   Moved from CORE_Engine by #249 with the same messages and results.
'
' PUBLIC SURFACE
'   None outside this VBA project. Calculate, FxSourceText and
'   FxTableFingerprint are Public for M_Main; Option Private Module keeps
'   them off the supported external surface.
'
' STATE OWNERSHIP
'   Stateless: the run state is CORE_Engine's. Reads and writes the sheets
'   of ThisWorkbook; changes no Excel application setting.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                                     RUN
'
'------------------------------------------------------------------------------
'

Public Function Calculate( _
    ByVal WriteOutputs As Boolean) As Boolean
'
'------------------------------------------------------------------------------
'                                RUN THE ENGINE
'------------------------------------------------------------------------------
' PURPOSE
'   Run the engine once: read the inputs, have the core calculate every leg,
'   transaction and netting set, and write the outputs.
'
' WHY THIS EXISTS
'   M_Main starts every run through this one entry point, which fixes the
'   order of the steps and withdraws the results after a failure. The core
'   (CORE_Engine) never touches a sheet: this procedure reads the tables it
'   needs and writes the rows it builds (#249).
'
' INPUTS
'   WriteOutputs
'     True writes every output sheet; False validates only: it clears the
'     output tables and writes the Checks sheet and the run summary.
'
' RETURNS
'   True when the run completed. Individual transactions may still have
'   been rejected; the Checks sheet lists them. False when an input sheet,
'   input table or Params layout is not as expected, or a parameter, a
'   Params table or the netting sets could not be loaded, or an output
'   sheet or output header name is missing.
'
' BEHAVIOR
'   - Resets the state of the core and clears the old outputs first, for
'     validation too, so that a failed or validation-only run can never
'     leave earlier results looking current
'   - Checks the layout, then reads and loads the parameters, the FX,
'     haircut and risk-weight tables and the netting sets, and stops at the
'     first step that fails
'   - Classifies the run, reads and loads the legs, builds the
'     transactions, checks and computes the netting sets
'   - Writes Results, Positions and LegCalc when WriteOutputs is True
'   - Writes the Checks sheet and the run summary in every case
'   - Keeps a copy of the inputs it read when it completed and wrote its
'     results, for the status line of Results (#373)
'
' ERROR POLICY
'   Raises ERR_CHECKS_WRITE when the Checks sheet cannot be written, after
'   clearing the other output sheets. Any other error clears the output
'   sheets, is logged on Checks and in the run summary, and is raised with
'   its original number, source and description.
'
' DEPENDENCIES
'   The layout check, read and write procedures of this module; the load,
'   check and compute procedures of CORE_Engine; CORE_Config for the
'   severities and ERR_CHECKS_WRITE.
'
' NOTES
'   The source of ERR_CHECKS_WRITE is the literal "M_Engine.Calculate".
'
' STATE OWNERSHIP
'   Resets the run state of CORE_Engine, which the core then fills for this
'   run.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Engine.Calculate"

    Dim StartTime       As Double   'Timer value at the start
    Dim ChecksFailure   As String   'Why the Checks sheet could not be written
    Dim Values          As Variant  'Rows of a Params table, as Value
    Dim Values2         As Variant  'The same rows, as Value2
    Dim Block           As Variant  'Rows of an input sheet
    Dim FirstRow        As Long     'Sheet row of the first row read
    Dim ErrNumber       As Long     'Unexpected error: number
    Dim ErrSource       As String   'Unexpected error: source
    Dim ErrDescription  As String   'Unexpected error: description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Note the start time and clear the state of the previous run
        StartTime = Timer
        CORE_Engine.ResetState
    'Enable controlled error handling
        On Error GoTo Failed

'------------------------------------------------------------------------------
' LOAD INPUTS
'------------------------------------------------------------------------------
    'Clear old outputs first, for validation too, so that a failed or
    'validation-only run can never leave earlier results looking current
        ClearOutputSheets
    'Check the layout; stop when it is not as expected
        If Not ValidateSchema() Then GoTo Finish
    'Read and load the parameters and the Params tables; stop at the first
    'step that fails
        If Not CORE_Engine.LoadParams(ParamValues()) Then GoTo Finish
        ReadNamedTable NM_FX_TABLE, FX_COL_RATE + 1, Values, Values2, FirstRow
        If Not CORE_Engine.LoadFXTable(Values, Values2, FirstRow) Then GoTo Finish
        ReadNamedTable NM_HC_TABLE, HC_REGIMES, Values, Values2, FirstRow
        If Not CORE_Engine.LoadHaircutTable(Values, Values2, FirstRow) Then GoTo Finish
        ReadNamedTable NM_RW_TABLE, RW_REGIMES, Values, Values2, FirstRow
        If Not CORE_Engine.LoadRiskWeightTable(Values, Values2, FirstRow) Then GoTo Finish
    'Read and load the netting sets; stop when they cannot be loaded
        ReadInputBlock SH_NS, NS_NCOLS, 0, Block, FirstRow
        If Not CORE_Engine.LoadNettingSets(Block, FirstRow) Then GoTo Finish
    'Classify the run as regulatory or what-if
        CORE_Engine.ClassifyRun

'------------------------------------------------------------------------------
' CALCULATE
'------------------------------------------------------------------------------
    'Read the legs, build the transactions, check and compute the netting sets
        ReadInputBlock SH_TX, TX_NCOLS, TX_COMMENT, Block, FirstRow
        CORE_Engine.LoadLegs Block, FirstRow
        CORE_Engine.BuildTransactions
        CORE_Engine.CheckNettingSets
        CORE_Engine.ComputeNettingSets
    'Write the detailed outputs unless the run only validates
        If WriteOutputs Then
            WriteResults
            WritePositions
            WriteLegCalc
        End If
    'Report the run as completed
        Calculate = True

'------------------------------------------------------------------------------
' WRITE CHECKS AND RUN SUMMARY
'------------------------------------------------------------------------------
Finish:
    'Withdraw the results and raise when the Checks sheet cannot be written
        If Not WriteChecks(ChecksFailure) Then
            Calculate = False
            ClearOutputSheets
            WriteRunInfo Timer - StartTime, False, WriteOutputs, "the Checks sheet could not be written (" & _
                ChecksFailure & "); results withdrawn"
            On Error GoTo 0
            Err.Raise ERR_CHECKS_WRITE, "M_Engine.Calculate", _
                "The Checks sheet could not be written (" & ChecksFailure & _
                "); results withdrawn. Unprotect or repair the Checks sheet and run again."
        End If
    'Keep a copy of the inputs when the run wrote its results, so that
    'Results says OUT OF DATE after an edit (#373)
        If Calculate And WriteOutputs Then
            StoreRunInputs
        End If
    'Write the run summary
        WriteRunInfo Timer - StartTime, Calculate, WriteOutputs, vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Capture the original error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'Withdraw everything written so far and log the original error, both
    'best effort
        Calculate = False
        On Error Resume Next
        ClearOutputSheets
        CORE_Engine.LogMsg "RUN-ERROR", vbNullString, PROC_NAME, SEV_ERROR, vbNullString, vbNullString, "Run stopped by error " & ErrNumber & ": " & _
            ErrDescription & " - results withdrawn."
        WriteChecks ChecksFailure
        WriteRunInfo Timer - StartTime, False, WriteOutputs, "error " & ErrNumber & ": " & ErrDescription
    'Restore normal error handling
        On Error GoTo 0
    'Raise the original error unchanged
        Err.Raise ErrNumber, ErrSource, ErrDescription

End Function

'
'------------------------------------------------------------------------------
'
'                                 LAYOUT CHECK
'
'------------------------------------------------------------------------------
'

Private Function ValidateSchema() As Boolean

'
'------------------------------------------------------------------------------
'                          CHECK THE WORKBOOK LAYOUT
'------------------------------------------------------------------------------
' PURPOSE
'   Check the workbook layout before anything is read: every sheet, every
'   workbook name that locates a table or a parameter, and the header text
'   of every column the engine reads.
'
' WHY THIS EXISTS
'   The engine reads by column number, so a header that differs means a
'   column was inserted, deleted or moved.
'
' INPUTS
'   None
'
' RETURNS
'   True when the layout is as expected; otherwise False with the problems
'   found logged (missing sheets first; then the first header mismatch of
'   each table), and the run stops.
'
' BEHAVIOR
'   - Checks that every sheet exists; stops when one is missing
'   - Compares the headers of the input tables and the Params tables
'   - Checks the header names of the output sheets
'   - Checks the workbook name of every parameter
'
' ERROR POLICY
'   Layout problems are logged as ERROR messages, not raised.
'
' DEPENDENCIES
'   SheetPresent, HeaderProblems, NamedHeaderProblems, ParameterCodes;
'   CORE_Config for the sheet, header and name constants; M_Sheets for
'   TableHeaderRow, TableHeaderName and NamedCell; CORE_Engine.LogMsg.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.ValidateSchema"

    Dim SheetNames  As Variant  'Sheets the engine needs
    Dim Codes       As Variant  'Parameter codes
    Dim Problems    As Long     'Problems found
    Dim ItemIndex   As Long     'Position in a list

'------------------------------------------------------------------------------
' SHEETS
'------------------------------------------------------------------------------
    'Log every missing sheet
        SheetNames = Array(SH_PARAMS, SH_NS, SH_TX, SH_RESULTS, SH_POSITIONS, SH_LEGCALC, SH_CHECKS)
        For ItemIndex = LBound(SheetNames) To UBound(SheetNames)
            If Not SheetPresent(VBA.CStr(SheetNames(ItemIndex))) Then
                CORE_Engine.LogMsg "LAYOUT-SHEET", vbNullString, PROC_NAME, SEV_ERROR, VBA.CStr(SheetNames(ItemIndex)), vbNullString, _
                    "Sheet missing - rebuild the workbook from the template."
                Problems = Problems + 1
            End If
        Next ItemIndex
    'Stop when a sheet is missing
        If Problems > 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' TABLE HEADERS
'------------------------------------------------------------------------------
    'Compare the headers of the input tables and the Params tables
        Problems = Problems + HeaderProblems(SH_NS, TableHeaderRow(SH_NS), NS_HEADERS, NM_NS_HEADER)
        Problems = Problems + HeaderProblems(SH_TX, TableHeaderRow(SH_TX), TX_HEADERS, NM_TX_HEADER)
        Problems = Problems + NamedHeaderProblems(NM_HC_TABLE, HC_HEADERS)
        Problems = Problems + NamedHeaderProblems(NM_RW_TABLE, RW_HEADERS)
        Problems = Problems + NamedHeaderProblems(NM_FX_TABLE, FX_HEADERS)
        Problems = Problems + NamedHeaderProblems(NM_PRM_CODE, PRM_CODE_HEADER)
        Problems = Problems + NamedHeaderProblems(NM_PRM_VALUE, PRM_VALUE_HEADER)
    'Check the header name of every output sheet
        SheetNames = Array(SH_RESULTS, SH_POSITIONS, SH_LEGCALC, SH_CHECKS)
        For ItemIndex = LBound(SheetNames) To UBound(SheetNames)
            If TableHeaderRow(VBA.CStr(SheetNames(ItemIndex))) = 0 Then
                CORE_Engine.LogMsg "LAYOUT-OUTPUT-NAME", vbNullString, PROC_NAME, SEV_ERROR, VBA.CStr(SheetNames(ItemIndex)), vbNullString, "Workbook name '" & _
                    TableHeaderName(VBA.CStr(SheetNames(ItemIndex))) & _
                    "' is missing or no longer refers to the first header cell in column C."
                Problems = Problems + 1
            End If
        Next ItemIndex

'------------------------------------------------------------------------------
' PARAMETER NAMES
'------------------------------------------------------------------------------
    'Check the workbook name of every parameter
        Codes = ParameterCodes()
        For ItemIndex = LBound(Codes) To UBound(Codes)
            If NamedCell(VBA.CStr(Codes(ItemIndex))) Is Nothing Then
                CORE_Engine.LogMsg "LAYOUT-PARAM-NAME", VBA.CStr(Codes(ItemIndex)), PROC_NAME, SEV_ERROR, SH_PARAMS, VBA.CStr(Codes(ItemIndex)), "Workbook name of parameter missing or broken."
                Problems = Problems + 1
            End If
        Next ItemIndex
    'Pass only when no problem was found
        ValidateSchema = (Problems = 0)

End Function

Private Function ParameterCodes() As Variant

'
'------------------------------------------------------------------------------
'                           LIST THE PARAMETER CODES
'------------------------------------------------------------------------------
' PURPOSE
'   The codes of every parameter the engine reads, in Params order.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the codes in Params order
        ParameterCodes = Array(PRM_ASOF, PRM_REPCCY, PRM_REGIME, PRM_DAYSYEAR, PRM_HCBASE, PRM_HOLD_REPO, _
            PRM_HOLD_CMT, PRM_HOLD_LARGE, PRM_HFX, PRM_NONELIG, PRM_NETW, PRM_GROSSW, _
            PRM_NTHRESH, PRM_CAPRATIO)

End Function

Private Function SheetPresent( _
    ByVal SheetName As String) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER A SHEET EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether this workbook has a worksheet with the given tab name.
'
' NOTES
'   The tab name is compared ignoring case.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.SheetPresent"

    Dim Sheet       As Worksheet    'Each worksheet

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Return True at the first worksheet with that tab name
        For Each Sheet In ThisWorkbook.Worksheets
            If VBA.StrComp(Sheet.Name, SheetName, vbTextCompare) = 0 Then
                SheetPresent = True
                Exit Function
            End If
        Next Sheet

End Function

Private Function HeaderProblems( _
    ByVal SheetName As String, _
    ByVal HeaderRow As Long, _
    ByVal Expected As String, _
    ByVal HeaderName As String) As Long
'
'------------------------------------------------------------------------------
'                    COMPARE THE HEADERS OF AN INPUT TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the header row of an input table with the expected headers,
'   ignoring case, spaces and line breaks; an empty expected entry is a
'   column that is not read.
'
' WHY THIS EXISTS
'   The engine reads input columns by number; a moved column must stop the
'   run before anything is read.
'
' INPUTS
'   SheetName
'     The input sheet.
'
'   HeaderRow
'     Sheet row of the headers; 0 when the workbook name is missing.
'
'   Expected
'     The expected headers, separated by "|", from column 1 of the table.
'
'   HeaderName
'     The workbook name that locates the header row, for the message.
'
' RETURNS
'   0 when they match; 1 with the first difference logged otherwise.
'
' BEHAVIOR
'   Logs a missing header name; otherwise compares the headers column by
'   column and logs the first difference.
'
' ERROR POLICY
'   Differences are logged as ERROR messages, not raised.
'
' DEPENDENCIES
'   HeaderKey, CORE_Engine.LogMsg; M_Sheets for GetSheet and TableCell;
'   CORE_Util.SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.HeaderProblems"

    Dim Parts()     As String       'Expected headers, 0-based
    Dim Sheet       As Worksheet    'The input sheet
    Dim Found       As String       'Header in the sheet
    Dim Col         As Long         'Position in Parts; column Col + 1

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Report a missing or broken header name
        If HeaderRow = 0 Then
            CORE_Engine.LogMsg "LAYOUT-HEADER-NAME", vbNullString, PROC_NAME, SEV_ERROR, SheetName, vbNullString, "Workbook name '" & HeaderName & _
                "' is missing or no longer refers to the first header cell in column C."
            HeaderProblems = 1
            Exit Function
        End If
    'Split the expected headers
        Set Sheet = GetSheet(SheetName)
        Parts = Split(Expected, "|")
    'Compare every read column and report the first difference
        For Col = 0 To UBound(Parts)
            If VBA.Len(Parts(Col)) > 0 Then
                Found = SafeStr(TableCell(Sheet, HeaderRow, Col + 1).Value)
                If HeaderKey(Found) <> HeaderKey(Parts(Col)) Then
                    CORE_Engine.LogMsg "LAYOUT-HEADER", Parts(Col), PROC_NAME, SEV_ERROR, SheetName, vbNullString, "Column " & (Col + 1) & " header is '" & Found & _
                        "', expected '" & Parts(Col) & "': a column was inserted, deleted or moved.", HeaderRow
                    HeaderProblems = 1
                    Exit Function
                End If
            End If
        Next Col

End Function

Private Function NamedHeaderProblems( _
    ByVal NameText As String, _
    ByVal Expected As String) As Long
'
'------------------------------------------------------------------------------
'                    COMPARE THE HEADERS OF A PARAMS TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the cells from a workbook name's top-left cell rightwards with
'   the expected headers of a Params table or parameter column.
'
' WHY THIS EXISTS
'   The Params tables are located by workbook names and read by offset; a
'   moved column must stop the run before anything is read.
'
' INPUTS
'   NameText
'     The workbook name of the table or column.
'
'   Expected
'     The expected headers, separated by "|"; an empty entry is not read.
'
' RETURNS
'   0 when they match; 1 with the problem logged otherwise.
'
' BEHAVIOR
'   Logs a missing workbook name; otherwise compares the headers cell by
'   cell and logs the first difference, with a note when the FX table still
'   has the rate header from before the market quote (OldFxHeaderNote).
'
' ERROR POLICY
'   Differences are logged as ERROR messages, not raised.
'
' DEPENDENCIES
'   HeaderKey, OldFxHeaderNote, CORE_Engine.LogMsg; M_Sheets.NamedCell;
'   CORE_Util.SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.NamedHeaderProblems"

    Dim Cell        As Range    'The name's top-left cell
    Dim Parts()     As String   'Expected headers, 0-based
    Dim Found       As String   'Header in the sheet
    Dim Col         As Long     'Position in Parts

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Report a missing or broken workbook name
        Set Cell = NamedCell(NameText)
        If Cell Is Nothing Then
            CORE_Engine.LogMsg "LAYOUT-TABLE-NAME", vbNullString, PROC_NAME, SEV_ERROR, SH_PARAMS, NameText, "Workbook name missing or broken - rebuild from the template."
            NamedHeaderProblems = 1
            Exit Function
        End If
    'Split the expected headers
        Parts = Split(Expected, "|")
    'Compare every read cell and report the first difference
        For Col = 0 To UBound(Parts)
            If VBA.Len(Parts(Col)) > 0 Then
                Found = SafeStr(Cell.Offset(0, Col).Value)
                If HeaderKey(Found) <> HeaderKey(Parts(Col)) Then
                    CORE_Engine.LogMsg "LAYOUT-TABLE-HEADER", Parts(Col), PROC_NAME, SEV_ERROR, SH_PARAMS, NameText, "Header '" & Found & "' found where '" & Parts(Col) & _
                        "' was expected." & OldFxHeaderNote(NameText, Cell, UBound(Parts)), Cell.Row
                    NamedHeaderProblems = 1
                    Exit Function
                End If
            End If
        Next Col

End Function

Private Function OldFxHeaderNote( _
    ByVal NameText As String, _
    ByVal Cell As Range, _
    ByVal RateColumn As Long) As String
'
'------------------------------------------------------------------------------
'               TELL HOW TO MOVE AN FX TABLE TO THE MARKET QUOTE
'------------------------------------------------------------------------------
' PURPOSE
'   The note added to a header difference of the FX table when its rate
'   column still has the header from before the market quote; otherwise
'   an empty string.
'
' WHY THIS EXISTS
'   The rates of such a table are the inverse of what the engine reads, so
'   the user must invert them: they are never converted silently.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Only the FX table has a header from before the market quote
        If VBA.StrComp(NameText, NM_FX_TABLE, vbTextCompare) <> 0 Then Exit Function
    'Give the note when its rate column still has the old header
        If HeaderKey(SafeStr(Cell.Offset(0, RateColumn).Value)) = HeaderKey(FX_HEADER_BEFORE_MARKET) Then
            OldFxHeaderNote = " FX rates are now units of the currency per 1 unit of the reporting " & _
                "currency (#397): invert every rate and rename the headers; the rates are not converted for you."
        End If

End Function

Private Function HeaderKey( _
    ByVal Header As String) As String
'
'------------------------------------------------------------------------------
'                              NORMALISE A HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Normalise a header for comparison: upper case, without spaces, tabs or
'   line breaks.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Remove spaces, tabs and line breaks, then convert to upper case
        HeaderKey = VBA.UCase$(Replace(Replace(Replace(Replace(Header, " ", vbNullString), vbTab, vbNullString), _
            vbCr, vbNullString), vbLf, vbNullString))

End Function

'
'------------------------------------------------------------------------------
'
'                                    INPUTS
'
'------------------------------------------------------------------------------
'

Private Function ParamValues() As Collection
'
'------------------------------------------------------------------------------
'                           READ THE PARAMETER VALUES
'------------------------------------------------------------------------------
' PURPOSE
'   Read the value of every parameter through the workbook name equal to its
'   code, keyed by the code, for CORE_Engine.LoadParams.
'
' RETURNS
'   A Collection of the values (Value2 of each name's cell; Empty for a
'   name that does not resolve), keyed by code.
'
' DEPENDENCIES
'   ParameterCodes; M_Sheets.GetParam.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.ParamValues"

    Dim Values      As Collection   'The values read
    Dim Codes       As Variant      'Parameter codes
    Dim ItemIndex   As Long         'Position in Codes

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read each parameter under its code
        Set Values = New Collection
        Codes = ParameterCodes()
        For ItemIndex = LBound(Codes) To UBound(Codes)
            Values.Add GetParam(VBA.CStr(Codes(ItemIndex))), VBA.CStr(Codes(ItemIndex))
        Next ItemIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the values
        Set ParamValues = Values

End Function

Private Sub ReadNamedTable( _
    ByVal NameText As String, _
    ByVal ColumnCount As Long, _
    ByRef Values As Variant, _
    ByRef Values2 As Variant, _
    ByRef FirstRow As Long)
'
'------------------------------------------------------------------------------
'                           READ A TABLE OF PARAMS
'------------------------------------------------------------------------------
' PURPOSE
'   Read the rows of a Params table below its named header cell, down to the
'   first row whose key cell is blank and not a worksheet error value.
'
' WHY THIS EXISTS
'   The FX, haircut and risk-weight tables end at their first blank key; the
'   core reads the keys as Value and the numbers as Value2, so both are
'   read in one block each.
'
' INPUTS
'   NameText
'     The workbook name of the header cell of the key column.
'
'   ColumnCount
'     The columns read, from the key column.
'
'   Values
'     Receives the rows as Range.Value; Empty when the table has no row.
'
'   Values2
'     Receives the same rows as Range.Value2.
'
'   FirstRow
'     Receives the sheet row of the first row.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the rows below the header whose key cell is not blank or holds
'   an error value, then reads them in one block.
'
' ERROR POLICY
'   Errors are not handled here; a name that does not resolve, which
'   ValidateSchema reports first, reaches the handler of Calculate.
'
' DEPENDENCIES
'   M_Sheets.NamedCell; CORE_Util.IsBlankCell.
'
' NOTES
'   ColumnCount is at least 3, so a single row still reads as a 2-D array.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.ReadNamedTable"

    Dim Header      As Range    'Header cell of the key column
    Dim RowCount    As Long     'Rows of the table

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Locate the table and start with no row
        Set Header = NamedCell(NameText)
        FirstRow = Header.Row + 1
        Values = Empty
        Values2 = Empty
    'Count the rows down to the first blank key, past an error value
        Do While Not IsBlankCell(Header.Offset(RowCount + 1, 0).Value) Or _
            IsError(Header.Offset(RowCount + 1, 0).Value)
            RowCount = RowCount + 1
        Loop
    'Read the rows in one block each
        If RowCount > 0 Then
            Values = Header.Offset(1, 0).Resize(RowCount, ColumnCount).Value
            Values2 = Header.Offset(1, 0).Resize(RowCount, ColumnCount).Value2
        End If

End Sub

Private Sub ReadInputBlock( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long, _
    ByVal IgnoredColumn As Long, _
    ByRef Block As Variant, _
    ByRef FirstRow As Long)
'
'------------------------------------------------------------------------------
'                           READ AN INPUT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Read the rows of an input table, from its first data row to its last
'   row with data, in one block.
'
' WHY THIS EXISTS
'   The core reads the netting sets and the legs from an array; one read
'   of the whole table is much faster than a read per cell.
'
' INPUTS
'   SheetName
'     The input sheet.
'
'   ColumnCount
'     The input columns of its table.
'
'   IgnoredColumn
'     A column that does not count as data; 0 for none.
'
'   Block
'     Receives the rows as Range.Value2; Empty when no row holds data.
'
'   FirstRow
'     Receives the sheet row of the first row.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the last row with data in any input column other than
'   IgnoredColumn and reads the rows down to it.
'
' ERROR POLICY
'   Errors are not handled here; they reach the handler of Calculate.
'
' DEPENDENCIES
'   M_Sheets for GetSheet, TableFirstRow, LastDataRowAny and TableRange.
'
' NOTES
'   ColumnCount is above 1, so a single row still reads as a 2-D array.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.ReadInputBlock"

    Dim Sheet       As Worksheet    'The input sheet
    Dim LastRow     As Long         'Last row with data

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Find the rows with data
        Set Sheet = GetSheet(SheetName)
        FirstRow = TableFirstRow(SheetName)
        LastRow = LastDataRowAny(Sheet, FirstRow, ColumnCount, IgnoredColumn)
    'Read them in one block, or none
        Block = Empty
        If LastRow >= FirstRow Then
            Block = TableRange(Sheet, FirstRow, 1, LastRow, ColumnCount).Value2
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                                   OUTPUTS
'
'------------------------------------------------------------------------------
'

Private Sub ClearOutputSheets()

'
'------------------------------------------------------------------------------
'                           CLEAR THE OUTPUT TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Clear the Results, Positions and LegCalc tables before a run, and the
'   copy of the inputs of the last run. Checks is cleared and rewritten by
'   WriteChecks.
'
' WHY THIS EXISTS
'   A failed or validation-only run must never leave earlier results
'   looking current.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the data rows of each output table whose sheet and header name
'   can be located, then the copy of the inputs of the last run, so that
'   the status line of Results shows nothing until a run completes (#373).
'
' ERROR POLICY
'   A table whose sheet or header name is missing is skipped, so that
'   ValidateSchema reports it on Checks and the run stops there.
'
' DEPENDENCIES
'   SheetPresent; M_Sheets for TableFirstRow, GetSheet, ClearOutputBlock
'   and ClearRunInputs.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Engine.ClearOutputSheets"

    Dim SheetNames      As Variant  'Output sheets cleared
    Dim ColumnCounts    As Variant  'Their table widths
    Dim FirstRow        As Long     'First data row; 0 when the table cannot be located
    Dim ItemIndex       As Long     'Position in the lists

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'List the output tables and their widths
        SheetNames = Array(SH_RESULTS, SH_POSITIONS, SH_LEGCALC)
        ColumnCounts = Array(RS_NCOLS, PS_NCOLS, LC_NCOLS)
    'Clear each table that can be located
        For ItemIndex = LBound(SheetNames) To UBound(SheetNames)
            If SheetPresent(VBA.CStr(SheetNames(ItemIndex))) Then
                FirstRow = TableFirstRow(VBA.CStr(SheetNames(ItemIndex)))
                If FirstRow > 0 Then
                    ClearOutputBlock GetSheet(VBA.CStr(SheetNames(ItemIndex))), FirstRow, _
                        VBA.CLng(ColumnCounts(ItemIndex))
                End If
            End If
        Next ItemIndex
    'Forget the inputs of the last run
        ClearRunInputs

End Sub

Private Sub WriteResults()

'
'------------------------------------------------------------------------------
'                           WRITE THE RESULTS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Write the rows CORE_Engine.ResultsRows builds, one per netting set and
'   the TOTAL rows, then format them and set the TOTAL rows in bold.
'
' WHY THIS EXISTS
'   Results is the main output: one line per netting set with every figure
'   from E* to the own funds requirement.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates the Results table
'   - Formats the columns, then writes the rows
'   - Sets the TOTAL rows in bold
'
' ERROR POLICY
'   Errors are not handled here; they reach the handler of Calculate.
'
' DEPENDENCIES
'   CORE_Engine.ResultsRows; M_Sheets for GetSheet, OutputFirstRow,
'   FormatColumns, WriteBlock and TableRange; CORE_Config for RS_NCOLS.
'
' NOTES
'   The column formats are those of the Results table.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.WriteResults"

    Dim Sheet       As Worksheet    'Results sheet
    Dim TopRow      As Long         'First data row
    Dim Block()     As Variant      'Output rows
    Dim RowCount    As Long         'Rows written
    Dim TotalRows   As Long         'TOTAL rows written

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Locate the table and build the rows
        Set Sheet = GetSheet(SH_RESULTS)
        TopRow = OutputFirstRow(SH_RESULTS)
        RowCount = CORE_Engine.ResultsRows(Block, TotalRows)

'------------------------------------------------------------------------------
' WRITE AND FORMAT
'------------------------------------------------------------------------------
    'Format the columns first: a text-formatted cell keeps an ID such as
    '00123 as text, which a General cell would turn into a number (#413)
        FormatColumns Sheet, TopRow, RowCount, "@|@|@|@|0|0|0|0|0.0000|#,##0|#,##0|#,##0|#,##0|0|#,##0|#,##0|" & _
            "#,##0|#,##0|@|@|0.00%|#,##0|#,##0|@"
    'Write the rows
        WriteBlock Sheet, TopRow, Block, RowCount, RS_NCOLS
    'Set the TOTAL rows in bold
        TableRange(Sheet, TopRow + RowCount - TotalRows, 1, TopRow + RowCount - 1, RS_NCOLS).Font.Bold = True

End Sub

Private Sub WritePositions()

'
'------------------------------------------------------------------------------
'                          WRITE THE POSITIONS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Write the rows CORE_Engine.PositionsRows builds, positions with netting
'   and transactions without, and format them.
'
' WHY THIS EXISTS
'   Positions shows the terms of the formulas: the net positions, haircuts
'   and issue counts with netting, the sums and E* without.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates the Positions table and builds the rows
'   - Returns when there are none
'   - Formats the columns, then writes the rows
'
' ERROR POLICY
'   Errors are not handled here; they reach the handler of Calculate.
'
' DEPENDENCIES
'   CORE_Engine.PositionsRows; M_Sheets for GetSheet, OutputFirstRow,
'   FormatColumns and WriteBlock; CORE_Config for PS_NCOLS.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.WritePositions"

    Dim Sheet       As Worksheet    'Positions sheet
    Dim TopRow      As Long         'First data row
    Dim Block()     As Variant      'Output rows
    Dim RowCount    As Long         'Rows written

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Locate the table and build the rows
        Set Sheet = GetSheet(SH_POSITIONS)
        TopRow = OutputFirstRow(SH_POSITIONS)
        RowCount = CORE_Engine.PositionsRows(Block)

'------------------------------------------------------------------------------
' WRITE AND FORMAT
'------------------------------------------------------------------------------
    'Nothing to write without rows
        If RowCount = 0 Then
            Exit Sub
        End If
    'Format the columns first: a text-formatted cell keeps an ID such as
    '00123 as text, which a General cell would turn into a number (#413)
        FormatColumns Sheet, TopRow, RowCount, "@|@|@|@|@|0|0|#,##0|#,##0|#,##0|0.0000%|#,##0|#,##0|@|#,##0|" & _
            "#,##0|#,##0|#,##0"
    'Write the rows
        WriteBlock Sheet, TopRow, Block, RowCount, PS_NCOLS

End Sub

Private Sub WriteLegCalc()

'
'------------------------------------------------------------------------------
'                           WRITE THE LEGCALC SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Write the rows CORE_Engine.LegCalcRows builds, one per leg, and format
'   them.
'
' WHY THIS EXISTS
'   LegCalc shows how each leg was read, recognised and haircut.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Builds the rows; returns when there are no legs
'   - Locates the LegCalc table
'   - Formats the columns, then writes the rows
'
' ERROR POLICY
'   Errors are not handled here; they reach the handler of Calculate.
'
' DEPENDENCIES
'   CORE_Engine.LegCalcRows; M_Sheets for GetSheet, OutputFirstRow,
'   FormatColumns and WriteBlock; CORE_Config for LC_NCOLS.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.WriteLegCalc"

    Dim Sheet       As Worksheet    'LegCalc sheet
    Dim TopRow      As Long         'First data row
    Dim Block()     As Variant      'Output rows
    Dim RowCount    As Long         'Rows written

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Build the rows; nothing to write without legs
        RowCount = CORE_Engine.LegCalcRows(Block)
        If RowCount = 0 Then
            Exit Sub
        End If
    'Locate the table
        Set Sheet = GetSheet(SH_LEGCALC)
        TopRow = OutputFirstRow(SH_LEGCALC)

'------------------------------------------------------------------------------
' WRITE AND FORMAT
'------------------------------------------------------------------------------
    'Format the columns first: a text-formatted cell keeps an ID such as
    '00123 as text, which a General cell would turn into a number (#413)
        FormatColumns Sheet, TopRow, RowCount, "@|@|@|@|@|@|@|@|@|0.00|#,##0|#,##0|0.00%|0|0.0000|0.0000%|" & _
            "0.0000%|#,##0|@|@"
    'Write the rows
        WriteBlock Sheet, TopRow, Block, RowCount, LC_NCOLS

End Sub

Private Function WriteChecks( _
    ByRef Failure As String) As Boolean
'
'------------------------------------------------------------------------------
'                            WRITE THE CHECKS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Write the logged messages to the Checks sheet, errors in bold, or a
'   single "No issues found." line.
'
' WHY THIS EXISTS
'   Invalid inputs are reported on Checks rather than raised; Calculate
'   must know whether that report could be written.
'
' INPUTS
'   Failure
'     Set to the reason when writing failed; "" otherwise.
'
' RETURNS
'   True when the sheet was written. False when writing failed, with the
'   reason in Failure.
'
' BEHAVIOR
'   - Clears the Checks table
'   - Writes the rows of CORE_Engine.ChecksRows: "No issues found." when
'     nothing was logged, otherwise every message
'   - Sets the ERROR lines in bold
'
' ERROR POLICY
'   Contains any error and reports it through the result, never silently.
'
' DEPENDENCIES
'   CORE_Engine.ChecksRows; M_Sheets for GetSheet, OutputFirstRow,
'   ShowAllRows, ClearOutputBlock, FormatColumns, WriteBlock and TableCell.
'
' NOTES
'   The Row column keeps its number; the others are text.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_Engine.WriteChecks"
    Const CHECKS_FORMATS As String = "@|@||@|@|@|@|@"   'Severity, Sheet, Row, Reference, Message, Code, Field, Origin

    Dim ChecksSheet     As Worksheet    'Checks sheet
    Dim TopRow          As Long         'First Checks data row
    Dim OutputBlock()   As Variant      'Output rows
    Dim RowCount        As Long         'Rows written
    Dim MessageIndex    As Long         'Row

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Enable controlled error handling and start without a failure
        On Error GoTo Failed
        Failure = vbNullString

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Locate and clear the Checks table, showing the rows a filter hides so
    'that every line written is seen (#373)
        Set ChecksSheet = GetSheet(SH_CHECKS)
        TopRow = OutputFirstRow(SH_CHECKS)
        ShowAllRows ChecksSheet
        ClearOutputBlock ChecksSheet, TopRow, CK_NCOLS
    'Build the rows: one line when nothing was logged, otherwise one per
    'message
        RowCount = CORE_Engine.ChecksRows(OutputBlock)
    'Format the text columns before writing, so that a reference such as
    '00123 stays text (#413); the Row column keeps its number
        FormatColumns ChecksSheet, TopRow, RowCount, CHECKS_FORMATS
        WriteBlock ChecksSheet, TopRow, OutputBlock, RowCount, CK_NCOLS
    'Set the ERROR lines in bold
        For MessageIndex = 1 To RowCount
            If OutputBlock(MessageIndex, 1) = SEV_ERROR Then
                TableCell(ChecksSheet, TopRow + MessageIndex - 1, 1).Font.Bold = True
            End If
        Next MessageIndex
    'Report success
        WriteChecks = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Report the failure through the result
        Failure = "error " & Err.Number & ": " & Err.Description

End Function

Private Sub WriteRunInfo( _
    ByVal RunSeconds As Double, _
    ByVal Completed As Boolean, _
    ByVal WroteOutputs As Boolean, _
    ByVal Failure As String)
'
'------------------------------------------------------------------------------
'                            WRITE THE RUN SUMMARY
'------------------------------------------------------------------------------
' PURPOSE
'   Write the one-line run summary to the Results cell named NM_RUNINFO: a
'   failure, a validation stopped by input errors, a validation that went
'   through, a completed run with its counts, run class and duration, or a
'   run stopped by input errors.
'
' WHY THIS EXISTS
'   The summary tells at a glance whether the figures on the sheets are
'   current and complete.
'
' INPUTS
'   RunSeconds
'     Duration of the run, in seconds.
'
'   Completed
'     True when the run completed.
'
'   WroteOutputs
'     False for a validation-only run.
'
'   Failure
'     Why the run failed; "" when it did not.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Has CORE_Engine.RunSummary compose the first summary that applies
'   (failure, stopped validation, validation, completed run, run stopped by
'   input errors), with the FX source, and writes it to NM_RUNINFO. A stopped validation reads "Last validation <stamp> STOPPED
'   - see Checks sheet (n errors)", which Home and the printed header read
'   as STOPPED (#411).
'
' ERROR POLICY
'   Never raises: the summary is informative. A protected or missing
'   Results sheet, or a missing name, keeps its earlier summary.
'
' DEPENDENCIES
'   CORE_Engine.RunSummary, FxSourceText; M_Sheets.NamedCell.
'
' NOTES
'   The write is the only statement under On Error Resume Next.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_Engine.WriteRunInfo"

    Dim Summary     As String   'Summary line

'------------------------------------------------------------------------------
' COMPOSE
'------------------------------------------------------------------------------
    'Compose the summary
        Summary = CORE_Engine.RunSummary(RunSeconds, Completed, WroteOutputs, Failure, FxSourceText())

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the summary, best effort
        On Error Resume Next
        NamedCell(NM_RUNINFO).Value = Summary
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                                  FX SOURCE
'
'------------------------------------------------------------------------------
'

Public Function FxTableFingerprint() As String

'
'------------------------------------------------------------------------------
'                      FINGERPRINT THE FX TABLE AS IT IS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the fingerprint of the FX table of Params: its codes,
'   descriptions and rates down to the first blank code.
'
' WHY THIS EXISTS
'   Download prices keeps it in FX_PriceFingerprint once the rates are
'   written, and FxSourceText compares it with the table, so that a run
'   tells rates as downloaded from rates edited afterwards (#397).
'
' INPUTS
'   None
'
' RETURNS
'   TextHash of FX_FP_FORMAT and the text of the table; "" when the table
'   cannot be read.
'
' BEHAVIOR
'   FxBlockText writes each row as its three cells, with numbers in a form
'   that no locale changes.
'
' ERROR POLICY
'   Never raises: an unreadable table has no fingerprint.
'
' DEPENDENCIES
'   FxBlockText; CORE_Util.TextHash.
'
' NOTES
'   FX_FP_FORMAT names the layout of the text, so that a later change of it
'   makes every stored fingerprint differ instead of matching by chance.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Engine.FxTableFingerprint"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'An unreadable table has no fingerprint
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Hash the layout name and the text of the table
        FxTableFingerprint = TextHash(FX_FP_FORMAT & VBA.Chr$(29) & FxBlockText())

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Return the fingerprint
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the error once, then return no fingerprint
        Debug.Print PROC_NAME & ": error " & Err.Number & " - " & Err.Description
        FxTableFingerprint = vbNullString

End Function

Public Function FxSourceText() As String

'
'------------------------------------------------------------------------------
'                      STATE WHERE THE FX RATES CAME FROM
'------------------------------------------------------------------------------
' PURPOSE
'   Return the source of the rates of the FX table for the run summary and
'   the result line: Manual, the source and the date of a download, or
'   Manual edited after a download.
'
' WHY THIS EXISTS
'   The FX rates are an input of every exposure; a run records whether they
'   are as downloaded, and from where and of which day, or typed by hand
'   (#397).
'
' INPUTS
'   None
'
' RETURNS
'   - "Manual" when nothing was downloaded, or a hidden cell is missing
'   - "<source> of yyyy-mm-dd" when the table is as Download prices wrote
'     it, for example "ECB reference rate of 2026-09-30"
'   - "Manual (edited after <source> download)" when it changed since
'
' BEHAVIOR
'   Compares the fingerprint kept in FX_PriceFingerprint with that of the
'   table now.
'
' ERROR POLICY
'   Never raises: an unreadable cell gives "Manual".
'
' DEPENDENCIES
'   FxTableFingerprint; M_Sheets.NamedCell; CORE_Util.SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Engine.FxSourceText"

    Dim Source                  As String       'The source of the download
    Dim Stored                  As String       'The fingerprint of the table it wrote
    Dim DateValue               As Variant      'The date of its rates
    Dim Current                 As String       'The fingerprint of the table now

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Manual unless a download is found
        FxSourceText = FX_SOURCE_MANUAL
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ THE DOWNLOAD
'------------------------------------------------------------------------------
    'The three hidden cells must be there
        If NamedCell(NM_FX_PRICE_SRC) Is Nothing Or NamedCell(NM_FX_PRICE_FP) Is Nothing Or _
            NamedCell(NM_FX_PRICE_DATE) Is Nothing Then Exit Function
        Source = VBA.Trim$(SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2))
        Stored = VBA.Trim$(SafeStr(NamedCell(NM_FX_PRICE_FP).Value2))
        DateValue = NamedCell(NM_FX_PRICE_DATE).Value2
        If VBA.Len(Source) = 0 Or VBA.Len(Stored) = 0 Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'As downloaded, or edited since
        Current = FxTableFingerprint()
        If VBA.Len(Current) > 0 And Current = Stored And VBA.VarType(DateValue) = vbDouble Then
            FxSourceText = Source & " of " & VBA.Format$(VBA.CDate(DateValue), "yyyy-mm-dd")
        Else
            FxSourceText = FX_SOURCE_MANUAL & " (edited after " & Source & " download)"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Return the source
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the error once; an unreadable cell is no download
        Debug.Print PROC_NAME & ": error " & Err.Number & " - " & Err.Description
        FxSourceText = FX_SOURCE_MANUAL

End Function

Private Function FxBlockText() As String

'
'------------------------------------------------------------------------------
'                          WRITE THE FX TABLE AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Write the FX table of Params as one text, for its fingerprint.
'
' WHY THIS EXISTS
'   The fingerprint must change with any code, description or rate, and
'   not with the locale of the Excel that computes it.
'
' INPUTS
'   None
'
' RETURNS
'   Each row down to the first blank code, past a code that is a worksheet
'   error as the run reads them: code, description and rate,
'   Chr$(31) between cells and Chr$(30) after each row; a number written
'   with Str$.
'
' BEHAVIOR
'   Reads the three cells of each row from the header of the table.
'
' ERROR POLICY
'   Raises when the name of the table is missing; FxTableFingerprint
'   catches it.
'
' DEPENDENCIES
'   M_Sheets.NamedCell; CORE_Util for IsBlankCell and SafeStr.
'
' NOTES
'   None
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Engine.FxBlockText"

    Dim Header                  As Range        'Header cell of the FX table
    Dim RowIndex                As Long         'Row below it
    Dim ColIndex                As Long         'Cell of the row
    Dim Value                   As Variant      'Its value

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Each row down to the first blank code, past an error as the run does, each cell as text
        Set Header = NamedCell(NM_FX_TABLE)
        RowIndex = 1
        Do While Not IsBlankCell(Header.Offset(RowIndex, 0).Value) Or IsError(Header.Offset(RowIndex, 0).Value)
            For ColIndex = 0 To FX_COL_RATE
                Value = Header.Offset(RowIndex, ColIndex).Value2
                If VBA.VarType(Value) = vbDouble Then
                    FxBlockText = FxBlockText & VBA.Trim$(VBA.Str$(Value))
                Else
                    FxBlockText = FxBlockText & SafeStr(Value)
                End If
                FxBlockText = FxBlockText & VBA.IIf(ColIndex < FX_COL_RATE, VBA.Chr$(31), VBA.Chr$(30))
            Next ColIndex
            RowIndex = RowIndex + 1
        Loop
        Set Header = Nothing

End Function
