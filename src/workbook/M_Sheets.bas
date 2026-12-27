Attribute VB_Name = "M_Sheets"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_Sheets
'------------------------------------------------------------------------------
' PURPOSE
'   Locate the tables of the workbook through their workbook names, read
'   parameters and input columns, and write and format output blocks
'
' WHY THIS EXISTS
'   Every table is located through a workbook name. One set of sheet helpers
'   locates, reads and writes them the same way for the engine's host glue
'   (M_Engine), M_Main and M_Reconcile; the core never touches a sheet
'   (#249).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides GetSheet, TableCell, NamedCell, TableHeaderName,
'   TableHeaderRow, TableFirstRow, OutputFirstRow, TableRange, UsedLastRow,
'   LastDataRowAny, GetParam, ClearOutputBlock, WriteBlock,
'   FormatColumns, ShowAllRows, StoreRunInputs and ClearRunInputs.
'
' ERROR POLICY
'   NamedCell contains the expected lookup error and reports "not found"
'   instead. OutputFirstRow raises ERR_OUTPUT_LAYOUT when an output table
'   cannot be located. Every other error, for example a missing worksheet,
'   propagates to the caller.
'
' DEPENDENCIES
'   CORE_Config for sheet names, layout constants, workbook names and error
'   numbers; CORE_Util for IsBlankCell and SafeStr; the Excel object model.
'
' NOTES
'   Moved from CORE_Util unchanged by #249.
'
' PUBLIC SURFACE
'   None outside this VBA project. Every procedure is Public for in-project
'   use by the workbook modules; Option Private Module keeps them off the
'   supported external surface.
'
' STATE OWNERSHIP
'   Stateless. The helpers read and write the worksheets of ThisWorkbook
'   that their caller names; they change no Excel application setting.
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
'                                SHEET HELPERS
'
'------------------------------------------------------------------------------
'

Public Function GetSheet( _
    ByVal SheetName As String) As Worksheet
'
'------------------------------------------------------------------------------
'                          RETURN A WORKSHEET BY NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Return a worksheet of this workbook by tab name.
'
' WHY THIS EXISTS
'   Resolves sheet names against ThisWorkbook, whichever workbook is
'   active.
'
' INPUTS
'   SheetName
'     One of the SH_ constants in CORE_Config.
'
' RETURNS
'   The worksheet.
'
' BEHAVIOR
'   Looks the name up in ThisWorkbook.Worksheets.
'
' ERROR POLICY
'   A missing sheet raises "Subscript out of range" to the caller.
'
' DEPENDENCIES
'   ThisWorkbook; the SH_ constants of CORE_Config
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN SHEET
'------------------------------------------------------------------------------
    'Look the sheet up in this workbook
        Set GetSheet = ThisWorkbook.Worksheets(SheetName)

End Function

Public Function TableCell( _
    ByVal Sheet As Worksheet, _
    ByVal RowNumber As Long, _
    ByVal Column As Long) As Range
'
'------------------------------------------------------------------------------
'                             RETURN A TABLE CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Return the cell in a sheet row at a table column: column numbers count
'   from the first table column, right of the COL_OFFSET margin columns.
'
' WHY THIS EXISTS
'   Every table starts right of the margin columns, so callers count table
'   columns and this helper adds the offset.
'
' INPUTS
'   Sheet
'     The worksheet.
'
'   RowNumber
'     The sheet row.
'
'   Column
'     The table column, 1 for the first.
'
' RETURNS
'   The cell at RowNumber and sheet column Column + COL_OFFSET.
'
' BEHAVIOR
'   Adds COL_OFFSET to Column and returns Sheet.Cells at that position.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   COL_OFFSET in CORE_Config
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN CELL
'------------------------------------------------------------------------------
    'Shift the table column past the margin columns
        Set TableCell = Sheet.Cells(RowNumber, Column + COL_OFFSET)

End Function

Public Function NamedCell( _
    ByVal NameText As String) As Range
'
'------------------------------------------------------------------------------
'                      RESOLVE A WORKBOOK NAME TO A CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Return the top-left cell of a workbook name, or Nothing when the name
'   is missing or no longer refers to a cell.
'
' WHY THIS EXISTS
'   Tables and parameters are located through workbook names; callers need
'   "not found" as Nothing rather than an error.
'
' INPUTS
'   NameText
'     The workbook name.
'
' RETURNS
'   The top-left cell of the name's range; Nothing when the name is missing
'   or no longer refers to a range.
'
' BEHAVIOR
'   Reads the name's RefersToRange with errors suppressed and returns its
'   first cell when one was found.
'
' ERROR POLICY
'   Names(NameText) raises when no such name exists; that error is cleared
'   and Nothing is returned.
'
' DEPENDENCIES
'   ThisWorkbook.Names
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.NamedCell"

    Dim Target                  As Range        'The name's range

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Read the name's range; Target stays Nothing when the name is missing
        On Error Resume Next
        Set Target = ThisWorkbook.Names(NameText).RefersToRange
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Return the top-left cell of a resolved range
        If Not Target Is Nothing Then
            Set NamedCell = Target.Cells(1, 1)
        End If

End Function

Public Function TableHeaderName( _
    ByVal SheetName As String) As String
'
'------------------------------------------------------------------------------
'                       NAME THE HEADER CELL OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the workbook name of the first header cell of a sheet's table:
'   NM_NS_HEADER and NM_TX_HEADER for the inputs, NM_RS_HEADER and the
'   others for the output tables.
'
' WHY THIS EXISTS
'   Tables are located through the workbook name of their first header
'   cell, so their rows can move.
'
' INPUTS
'   SheetName
'     One of the SH_ constants in CORE_Config.
'
' RETURNS
'   The name; an empty string for a sheet whose table is not located this
'   way.
'
' BEHAVIOR
'   Maps SH_NS, SH_TX, SH_RESULTS, SH_POSITIONS, SH_LEGCALC, SH_CHECKS,
'   the two bank sheets and the two reconciliation sheets to their
'   NM_*_HEADER name.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   The SH_ and NM_*_HEADER constants of CORE_Config
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Map the sheet to the name of its first header cell
        Select Case SheetName
            Case SH_NS
                TableHeaderName = NM_NS_HEADER
            Case SH_TX
                TableHeaderName = NM_TX_HEADER
            Case SH_RESULTS
                TableHeaderName = NM_RS_HEADER
            Case SH_POSITIONS
                TableHeaderName = NM_PS_HEADER
            Case SH_LEGCALC
                TableHeaderName = NM_LC_HEADER
            Case SH_CHECKS
                TableHeaderName = NM_CK_HEADER
            Case SH_BANKNS
                TableHeaderName = NM_BN_HEADER
            Case SH_BANKTX
                TableHeaderName = NM_BT_HEADER
            Case SH_RECON
                TableHeaderName = NM_RC_HEADER
            Case SH_TXRECON
                TableHeaderName = NM_TR_HEADER
            Case Else
                'Leave the name empty for any other sheet
        End Select

End Function

Public Function TableHeaderRow( _
    ByVal SheetName As String) As Long
'
'------------------------------------------------------------------------------
'                       LOCATE THE HEADER ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the header row of a sheet's table, located through the workbook
'   name of its first header cell (TableHeaderName), which must be in
'   column C of that sheet. The rows can therefore move: a row inserted or
'   deleted above a table moves the name with it.
'
' WHY THIS EXISTS
'   A fixed header row would break when rows are inserted or deleted above
'   a table.
'
' INPUTS
'   SheetName
'     One of the SH_ constants in CORE_Config.
'
' RETURNS
'   The row; 0 when the sheet has no such name, or the name is missing,
'   broken, on another sheet or not in column C.
'
' BEHAVIOR
'   Looks up the header name, resolves it with NamedCell, and accepts the
'   cell only on the same sheet (compared case-insensitively) and in the
'   first table column.
'
' ERROR POLICY
'   Does not raise for a missing or broken name (see NamedCell).
'
' DEPENDENCIES
'   TableHeaderName, NamedCell, COL_OFFSET in CORE_Config
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.TableHeaderRow"

    Dim HeaderName              As String       'Workbook name of the header cell
    Dim Cell                    As Range        'The named cell

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Stop for a sheet whose table has no header name
        HeaderName = TableHeaderName(SheetName)
        If VBA.Len(HeaderName) = 0 Then
            Exit Function
        End If
    'Accept the named cell only on this sheet and in the first table column
        Set Cell = NamedCell(HeaderName)
        If Not Cell Is Nothing Then
            If VBA.StrComp(Cell.Worksheet.Name, SheetName, vbTextCompare) = 0 And _
                Cell.Column = COL_OFFSET + 1 Then
                TableHeaderRow = Cell.Row
            End If
        End If

End Function

Public Function TableFirstRow( _
    ByVal SheetName As String) As Long
'
'------------------------------------------------------------------------------
'                     LOCATE THE FIRST DATA ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the first data row of a sheet's table: the row below its
'   headers (TableHeaderRow).
'
' WHY THIS EXISTS
'   Callers read and write data rows, not the header row.
'
' INPUTS
'   SheetName
'     One of the SH_ constants in CORE_Config.
'
' RETURNS
'   The row; 0 when the header row cannot be located.
'
' BEHAVIOR
'   Adds one to the header row when it was found.
'
' ERROR POLICY
'   Does not raise for a missing or broken name (see TableHeaderRow).
'
' DEPENDENCIES
'   TableHeaderRow
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.TableFirstRow"

    Dim HeaderRow               As Long         'Header row

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Return the row below a located header row
        HeaderRow = TableHeaderRow(SheetName)
        If HeaderRow > 0 Then
            TableFirstRow = HeaderRow + 1
        End If

End Function

Public Function OutputFirstRow( _
    ByVal SheetName As String) As Long
'
'------------------------------------------------------------------------------
'                   LOCATE THE FIRST ROW OF AN OUTPUT TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Return the first data row of an output table (Results, Positions,
'   LegCalc, Checks): the row below the header cell its workbook name
'   refers to.
'
' WHY THIS EXISTS
'   An output written at a guessed row could leave rows of an earlier run
'   under the headers, so an output table that cannot be located stops
'   the run instead.
'
' INPUTS
'   SheetName
'     SH_RESULTS, SH_POSITIONS, SH_LEGCALC or SH_CHECKS.
'
' RETURNS
'   The first data row.
'
' BEHAVIOR
'   Locates the row with TableFirstRow and raises when it is 0.
'
' ERROR POLICY
'   Raises ERR_OUTPUT_LAYOUT when the name is missing, broken, on another
'   sheet or not in column C: an output written at a guessed row could
'   leave rows of an earlier run under the headers. Like a missing sheet,
'   this needs the workbook rebuilt from the template.
'
' DEPENDENCIES
'   TableFirstRow, TableHeaderName, ERR_OUTPUT_LAYOUT in CORE_Config
'
' NOTES
'   The error source is written as the literal "M_Sheets.OutputFirstRow",
'   the same value as PROC_NAME.
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.OutputFirstRow"

    Dim FirstRow                As Long         'First data row; 0 when the name cannot locate it

'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    'Raise when the output table cannot be located
        FirstRow = TableFirstRow(SheetName)
        If FirstRow = 0 Then
            Err.Raise ERR_OUTPUT_LAYOUT, "M_Sheets.OutputFirstRow", _
                "Workbook name '" & TableHeaderName(SheetName) & _
                "' is missing or no longer refers to " & _
                "the first header cell, in column C, of " & SheetName & _
                " - rebuild the workbook from the template."
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the located row
        OutputFirstRow = FirstRow

End Function

Public Function TableRange( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal FirstColumn As Long, _
    ByVal LastRow As Long, _
    ByVal LastColumn As Long) As Range
'
'------------------------------------------------------------------------------
'                        RETURN A BLOCK OF TABLE CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the block between two sheet rows and two table columns, as
'   TableCell counts them.
'
' WHY THIS EXISTS
'   Callers address blocks in table columns, like single cells.
'
' INPUTS
'   Sheet
'     The worksheet.
'
'   FirstRow
'     First sheet row of the block.
'
'   FirstColumn
'     First table column of the block, 1 for the first.
'
'   LastRow
'     Last sheet row of the block.
'
'   LastColumn
'     Last table column of the block.
'
' RETURNS
'   The range between the two corner cells.
'
' BEHAVIOR
'   Builds the two corner cells with TableCell and returns the range
'   between them.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   TableCell
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN RANGE
'------------------------------------------------------------------------------
    'Join the two corner cells
        Set TableRange = Sheet.Range(TableCell(Sheet, FirstRow, FirstColumn), _
            TableCell(Sheet, LastRow, LastColumn))

End Function

Public Function UsedLastRow( _
    ByVal Sheet As Worksheet) As Long
'
'------------------------------------------------------------------------------
'                       MEASURE THE USED ROWS OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Return the last row of a sheet's used range: the upper bound for every
'   data scan.
'
' WHY THIS EXISTS
'   Scans stop at the used range instead of the last row of the sheet.
'
' INPUTS
'   Sheet
'     The worksheet to measure.
'
' RETURNS
'   Row number of the bottom edge of Sheet.UsedRange.
'
' BEHAVIOR
'   Adds the row count of the used range to its first row, less one.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   Worksheet.UsedRange
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' MEASURE
'------------------------------------------------------------------------------
    'Bottom edge of the used range
        With Sheet.UsedRange
            UsedLastRow = .Row + .Rows.Count - 1
        End With

End Function

Public Function LastDataRowAny( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal ColumnCount As Long, _
    ByVal IgnoredColumn As Long) As Long
'
'------------------------------------------------------------------------------
'                         FIND THE LAST ROW WITH DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Find the last row with a value in any of the first ColumnCount columns,
'   so that a row whose ID is blank is still found.
'
' WHY THIS EXISTS
'   A scan on the ID column alone would miss a row whose ID is blank.
'
' INPUTS
'   Sheet
'     The worksheet to scan.
'
'   FirstRow
'     First row of the data area.
'
'   ColumnCount
'     Number of columns from the first table column.
'
'   IgnoredColumn
'     A column that does not count as data, such as a free-text comment;
'     0 for none.
'
' RETURNS
'   Row number of the last such row; FirstRow - 1 when there is none.
'
' BEHAVIOR
'   Reads the block from FirstRow to the last used row in one call, then
'   scans it upward and stops at the first row holding a value outside
'   IgnoredColumn. A one-cell block is read as a single value.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   UsedLastRow, TableRange, IsBlankCell
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.LastDataRowAny"

    Dim LastUsedRow             As Long         'Last row of the used range
    Dim Values                  As Variant      'Block values from FirstRow to LastUsedRow
    Dim BlockRow                As Long         'Row in Values, counted from the bottom
    Dim Col                     As Long         'Column in Values

'------------------------------------------------------------------------------
' SCAN
'------------------------------------------------------------------------------
    'Start from "no data row"
        LastDataRowAny = FirstRow - 1
    'Stop when the used range ends above the data area
        LastUsedRow = UsedLastRow(Sheet)
        If LastUsedRow < FirstRow Then
            Exit Function
        End If
    'Read the block in one call
        Values = TableRange(Sheet, FirstRow, 1, LastUsedRow, ColumnCount).Value
    'Test a one-cell block, which is read as a single value
        If Not IsArray(Values) Then
            If Not IsBlankCell(Values) Then
                LastDataRowAny = FirstRow
            End If
            Exit Function
        End If
    'Scan upward for the first row with a value outside the ignored column
        For BlockRow = UBound(Values, 1) To 1 Step -1
            For Col = 1 To UBound(Values, 2)
                If Col <> IgnoredColumn Then
                    If Not IsBlankCell(Values(BlockRow, Col)) Then
                        LastDataRowAny = FirstRow + BlockRow - 1
                        Exit Function
                    End If
                End If
            Next Col
        Next BlockRow

End Function

Public Function GetParam( _
    ByVal Code As String) As Variant
'
'------------------------------------------------------------------------------
'                            READ A NAMED PARAMETER
'------------------------------------------------------------------------------
' PURPOSE
'   Read one parameter value through the workbook name equal to its code.
'
' WHY THIS EXISTS
'   Parameters are located by workbook name, so their cells can move.
'
' INPUTS
'   Code
'     A PRM_ code from CORE_Config, for example "AsOfDate" (PRM_ASOF).
'
' RETURNS
'   The stored value of the name's top-left cell (Value2, so that a
'   Currency or date format does not convert or round it); Empty
'   when the name is missing or broken, which CORE_Engine.ValidateSchema
'   reports before any parameter is read.
'
' BEHAVIOR
'   Resolves the name with NamedCell and reads Value2 of the cell found.
'
' ERROR POLICY
'   Does not raise for a missing or broken name (see NamedCell).
'
' DEPENDENCIES
'   NamedCell; the PRM_ constants of CORE_Config
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.GetParam"

    Dim Cell                    As Range        'The name's top-left cell

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the stored value of a resolved name
        Set Cell = NamedCell(Code)
        If Not Cell Is Nothing Then
            GetParam = Cell.Value2
        End If

End Function

Public Sub ClearOutputBlock( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal ColumnCount As Long)
'
'------------------------------------------------------------------------------
'                            CLEAR AN OUTPUT TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Clear an output table before it is rewritten: values, bold and fill.
'
' WHY THIS EXISTS
'   Rows of an earlier run must not remain below a shorter new output.
'
' INPUTS
'   Sheet
'     The output worksheet.
'
'   FirstRow
'     First data row to clear.
'
'   ColumnCount
'     Number of columns from the first table column.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears contents, bold and fill from FirstRow to the last used row;
'   does nothing when the used range ends above FirstRow.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   UsedLastRow, TableRange
'
' NOTES
'   None
'
' STATE OWNERSHIP
'   Changes the cleared cells only. Number formats are left in place.
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.ClearOutputBlock"

    Dim LastUsedRow             As Long         'Last row of the used range

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Stop when the used range ends above the output rows
        LastUsedRow = UsedLastRow(Sheet)
        If LastUsedRow < FirstRow Then
            Exit Sub
        End If
    'Clear values, bold and fill; keep number formats
        With TableRange(Sheet, FirstRow, 1, LastUsedRow, ColumnCount)
            .ClearContents
            .Font.Bold = False
            .Interior.ColorIndex = xlNone
        End With

End Sub

Public Sub WriteBlock( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByRef Block() As Variant, _
    ByVal RowsToWrite As Long, _
    ByVal ColumnCount As Long)
'
'------------------------------------------------------------------------------
'                          WRITE AN ARRAY TO A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Write the first rows of a 2-D array to a sheet in one call.
'
' WHY THIS EXISTS
'   Callers build an output table in memory and write it in one
'   assignment instead of cell by cell.
'
' INPUTS
'   Sheet
'     The output worksheet.
'
'   FirstRow
'     Row receiving Block(1, *); the block starts in the first table
'     column.
'
'   Block
'     1-based 2-D array; it may have more rows than RowsToWrite.
'
'   RowsToWrite
'     Number of rows to write; nothing is written when it is 0.
'
'   ColumnCount
'     Number of columns to write.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns Block to the range of RowsToWrite rows and ColumnCount columns
'   from FirstRow.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   TableRange
'
' NOTES
'   Assigning the array to a smaller range writes only its top-left part.
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write nothing for an empty block
        If RowsToWrite <= 0 Then
            Exit Sub
        End If
    'Assign the top-left part of the array in one call
        TableRange(Sheet, FirstRow, 1, FirstRow + RowsToWrite - 1, ColumnCount).Value = Block

End Sub

Public Sub FormatColumns( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal RowsToFormat As Long, _
    ByVal Formats As String)
'
'------------------------------------------------------------------------------
'                         APPLY COLUMN NUMBER FORMATS
'------------------------------------------------------------------------------
' PURPOSE
'   Apply a number format to each column of an output block.
'
' WHY THIS EXISTS
'   Each output table passes its column formats as one string.
'
' INPUTS
'   Sheet
'     The output worksheet.
'
'   FirstRow
'     First row of the block.
'
'   RowsToFormat
'     Number of rows; nothing is formatted when it is 0.
'
'   Formats
'     One number format per table column from the first, separated by "|".
'     An empty entry leaves that column unchanged.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Splits Formats on "|" and sets the NumberFormat of each column that has
'   a non-empty entry.
'
' ERROR POLICY
'   Errors from Excel propagate to the caller.
'
' DEPENDENCIES
'   TableRange
'
' NOTES
'   None
'
' UPDATED
'   2026-10-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.FormatColumns"

    Dim Parts()                 As String       'Number formats, one per column, 0-based
    Dim Col                     As Long         'Position in Parts; column Col + 1

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Format nothing for an empty block
        If RowsToFormat <= 0 Then
            Exit Sub
        End If
    'Apply each non-empty format to its column
        Parts = Split(Formats, "|")
        For Col = 0 To UBound(Parts)
            If VBA.Len(Parts(Col)) > 0 Then
                TableRange(Sheet, FirstRow, Col + 1, _
                    FirstRow + RowsToFormat - 1, Col + 1).NumberFormat = Parts(Col)
            End If
        Next Col

End Sub

Public Sub ShowAllRows( _
    ByVal Sheet As Worksheet)
'
'------------------------------------------------------------------------------
'                         SHOW THE ROWS A FILTER HIDES
'------------------------------------------------------------------------------
' PURPOSE
'   Clear the filter criteria of a sheet, keeping its filter buttons, so
'   that the rows written next are all shown.
'
' WHY THIS EXISTS
'   A filter left on by the user would hide the rows an operation writes:
'   the reconciliation sheets and Checks call it before they write (#373).
'
' INPUTS
'   Sheet
'     The sheet whose filter criteria are cleared.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ShowAllData when the sheet is in filter mode.
'
' ERROR POLICY
'   Best effort: a sheet without a filter, or a host that cannot show the
'   rows, is left as it is.
'
' DEPENDENCIES
'   None
'
' NOTES
'   Moved from M_Reconcile, where it was private (#373).
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.ShowAllRows"

'------------------------------------------------------------------------------
' SHOW
'------------------------------------------------------------------------------
    'ShowAllData raises when no criterion is set
        On Error Resume Next
        If Sheet.FilterMode Then
            Sheet.ShowAllData
        End If
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0

End Sub

'
'------------------------------------------------------------------------------
'
'                            INPUTS OF THE LAST RUN
'
'------------------------------------------------------------------------------
'

Public Sub StoreRunInputs()

'
'------------------------------------------------------------------------------
'                    KEEP A COPY OF THE INPUTS THE RUN READ
'------------------------------------------------------------------------------
' PURPOSE
'   Copy the netting sets, the transactions and the Params sheet into the
'   hidden columns of Results named NM_ATRUN_NS, NM_ATRUN_TX and
'   NM_ATRUN_PARAMS, and write in the three cells of NM_INPUTS_ATRUN how
'   many rows of each were copied.
'
' WHY THIS EXISTS
'   The status line of Results compares, by formula, every input cell with
'   its copy: equal, the results are current; different, OUT OF DATE
'   (#373). The comparison needs no macro, so it holds with macros disabled.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads each input block from its first data cell (the row after the
'     header of NettingSets and Transactions, row 1 of Params in the first
'     column of NM_INPUTS_PARAMS), as the formulas of Results do, down to the
'     last row its sheet uses, so that rows inserted into a table are
'     copied too, as many columns as its copy
'   - Writes a text as "T:" and the text, so that an ID made only of digits
'     stays a text, an error value as "E:", a number or a Boolean as it is
'   - Writes the rows copied in NM_INPUTS_ATRUN: netting sets,
'     transactions, Params
'
' ERROR POLICY
'   Best effort, never raises: the status line is informative. A missing
'   name or table skips its block; its copy is then empty and the line
'   says OUT OF DATE, never current by mistake.
'
' DEPENDENCIES
'   NamedCell, TableFirstRow, GetSheet; CORE_Config for the names, sheet
'   names and COL_OFFSET.
'
' NOTES
'   Called by M_Engine.Calculate when a run completed and wrote its
'   results; the inputs do not change during a run.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.StoreRunInputs"

    Dim Counts                  As Range        'The cells that keep the rows copied
    Dim ParamsFirst             As Range        'The first row of the Params block

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Find the cells that keep the rows copied; without them nothing is kept
        On Error Resume Next
        Set Counts = ThisWorkbook.Names(NM_INPUTS_ATRUN).RefersToRange
        Err.Clear
        If Counts Is Nothing Then
            On Error GoTo 0
            Exit Sub
        End If
    'Copy each block, best effort
        CopyInputBlock NM_ATRUN_NS, GetSheet(SH_NS).Cells(TableFirstRow(SH_NS), COL_OFFSET + 1), _
            Counts.Cells(1, 1)
        Err.Clear
        CopyInputBlock NM_ATRUN_TX, GetSheet(SH_TX).Cells(TableFirstRow(SH_TX), COL_OFFSET + 1), _
            Counts.Cells(1, 2)
        Err.Clear
        Set ParamsFirst = ThisWorkbook.Names(NM_INPUTS_PARAMS).RefersToRange
        CopyInputBlock NM_ATRUN_PARAMS, ParamsFirst.Worksheet.Cells(1, ParamsFirst.Column), Counts.Cells(1, 3)
        Err.Clear
    'Restore normal error handling
        On Error GoTo 0
    'Release the references
        Set ParamsFirst = Nothing
        Set Counts = Nothing

End Sub

Public Sub ClearRunInputs()

'
'------------------------------------------------------------------------------
'                      FORGET THE INPUTS OF THE LAST RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the copy of the inputs kept by StoreRunInputs and the cells that
'   keep the rows copied.
'
' WHY THIS EXISTS
'   Without a completed run the status line of Results must show nothing:
'   it is cleared with the outputs, by a run before it starts, Validate
'   inputs and Clear outputs (#373).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the contents of the three copies and of NM_INPUTS_ATRUN.
'
' ERROR POLICY
'   Best effort, never raises; a missing name is skipped.
'
' DEPENDENCIES
'   ThisWorkbook.Names; CORE_Config for the names.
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
    Const PROC_NAME             As String = "M_Sheets.ClearRunInputs"

    Dim NameText                As Variant      'Each name cleared

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Clear the counts first, so that the line goes blank even if a copy stays
        On Error Resume Next
        For Each NameText In Array(NM_INPUTS_ATRUN, NM_ATRUN_NS, NM_ATRUN_TX, NM_ATRUN_PARAMS)
            ThisWorkbook.Names(VBA.CStr(NameText)).RefersToRange.ClearContents
            Err.Clear
        Next NameText
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub CopyInputBlock( _
    ByVal CopyName As String, _
    ByVal FirstCell As Range, _
    ByVal CountCell As Range)
'
'------------------------------------------------------------------------------
'                             COPY ONE INPUT BLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   Copy the block that starts at FirstCell, down to the last row its sheet
'   uses and as wide as the columns named CopyName, into them, a text as
'   "T:" and the text and an error value as "E:"; write the rows copied in
'   CountCell.
'
' ERROR POLICY
'   Errors propagate to StoreRunInputs, which skips the block. A block
'   without an error value makes SpecialCells raise; that error is cleared.
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sheets.CopyInputBlock"

    Dim Target                  As Range        'The copy
    Dim Used                    As Range        'The cells the sheet uses
    Dim RowCount                As Long         'Rows copied
    Dim Values                  As Variant      'The values of the block
    Dim Block                   As Range        'The block copied
    Dim Errors                  As Range        'Its cells holding an error value
    Dim ErrorCell               As Range        'Each of them
    Dim Kind                    As Variant      'Constants, then formulas
    Dim RowIndex                As Long         'Row of the block
    Dim ColIndex                As Long         'Column of the block

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Size the block: from its first cell to the last row the sheet uses
        Set Used = FirstCell.Worksheet.UsedRange
        RowCount = Used.Row + Used.Rows.Count - FirstCell.Row
        If RowCount < 2 Then RowCount = 2
    'Read the block, as wide as its copy
        Set Target = ThisWorkbook.Names(CopyName).RefersToRange
        Set Block = FirstCell.Resize(RowCount, Target.Columns.Count)
        Values = Block.Value2
    'Mark the texts and the error values
        For RowIndex = 1 To UBound(Values, 1)
            For ColIndex = 1 To UBound(Values, 2)
                If VBA.IsError(Values(RowIndex, ColIndex)) Then
                    Values(RowIndex, ColIndex) = "E:"
                ElseIf VBA.VarType(Values(RowIndex, ColIndex)) = vbString Then
                    Values(RowIndex, ColIndex) = "T:" & Values(RowIndex, ColIndex)
                End If
            Next ColIndex
        Next RowIndex
    'Mark the error values found by kind too, where Value2 does not return
    'them as errors (LibreOffice returns 0); none found raises, which is
    'cleared
        For Each Kind In Array(xlCellTypeConstants, xlCellTypeFormulas)
            Set Errors = Nothing
            On Error Resume Next
            Set Errors = Block.SpecialCells(Kind, xlErrors)
            Err.Clear
            On Error GoTo 0
            If Not Errors Is Nothing Then
                For Each ErrorCell In Errors.Cells
                    Values(ErrorCell.Row - Block.Row + 1, ErrorCell.Column - Block.Column + 1) = "E:"
                Next ErrorCell
            End If
        Next Kind
    'Write the copy, then the rows it holds
        Target.ClearContents
        Target.Resize(RowCount, Target.Columns.Count).Value2 = Values
        CountCell.Value2 = RowCount

End Sub
