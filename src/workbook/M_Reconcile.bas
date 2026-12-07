Attribute VB_Name = "M_Reconcile"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: M_Reconcile
'------------------------------------------------------------------------------
' PURPOSE
'   Read the bank sheets and the calculator's output sheets, run the
'   comparison of CORE_Reconcile and write the Reconciliation and
'   TransactionReconciliation sheets after each completed run; empty them
'   at the start of every operation.
'
' WHY THIS EXISTS
'   CORE_Reconcile works on arrays only. This module is the sheet side:
'   it locates the tables through their workbook names, checks the bank
'   headers and settings, and writes the rows, their row count and a
'   summary line that the run message repeats.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   For each of the two comparisons, in turn:
'     - the reconciliation sheet is emptied
'     - a stopped run, a damaged layout, a moved bank column or an
'       unusable setting leaves it empty, with the reason in its summary
'       cell; an empty bank table leaves it empty with "nothing to
'       reconcile"
'     - otherwise the comparison rows are written, with their count and the
'       summary line
'
' ERROR POLICY
'   A missing sheet or name, a moved column and an unusable setting are
'   reported in the summary cell and the run message, not raised: the run
'   itself has completed. Unexpected errors are raised to M_Main, which
'   reports them.
'
' DEPENDENCIES
'   CORE_Reconcile for the comparison; CORE_Util for the tables and names;
'   CORE_Config for the layout.
'
' NOTES
'   The ReconSummary sheet is formulas only: it reads the two reconciliation
'   sheets through their row-count names and follows their filters.
'
' PUBLIC SURFACE
'   None outside this VBA project. ReconcileAfterRun and
'   ClearReconciliations are Public for M_Main; Option Private Module keeps
'   them off the macro list.
'
' STATE OWNERSHIP
'   None. Writes the two reconciliation sheets and their named cells.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The two comparisons
    Private Const KIND_NS       As Long = 1     'BankNettingSets against Results
    Private Const KIND_TX       As Long = 2     'BankTransactions against LegCalc and Positions

    'Number formats of the reconciliation columns
    Private Const RC_FORMATS    As String = "@|0|@|@|@|#,##0.00|#,##0.00|#,##0.00|0.00%|@|@"   'One per column


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Function ReconcileAfterRun( _
    ByVal RunCompleted As Boolean) As String
'
'------------------------------------------------------------------------------
'                        RECONCILE AFTER A RUN OF THE ENGINE
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the bank sheets with the outputs of the run that has just
'   ended, and say how it went in a few lines for the run message.
'
' WHY THIS EXISTS
'   The reconciliation is part of Run SFT: the outputs and their comparison
'   are always of the same run.
'
' INPUTS
'   RunCompleted
'     True when the engine completed the run and wrote its outputs.
'
' RETURNS
'   One line per comparison that has something to say, joined by vbLf;
'   empty when the run stopped or neither bank sheet holds a row.
'
' BEHAVIOR
'   Runs ReconcileKind for the netting sets, then for the transactions.
'
' ERROR POLICY
'   As ReconcileKind.
'
' DEPENDENCIES
'   ReconcileKind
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
    Dim LineNs                  As String       'What the netting-set comparison says
    Dim LineTx                  As String       'What the transaction comparison says

'------------------------------------------------------------------------------
' RECONCILE
'------------------------------------------------------------------------------
    'Run both comparisons and join what they say
        LineNs = ReconcileKind(KIND_NS, RunCompleted)
        LineTx = ReconcileKind(KIND_TX, RunCompleted)
        If VBA.Len(LineNs) > 0 And VBA.Len(LineTx) > 0 Then
            ReconcileAfterRun = LineNs & vbLf & LineTx
        Else
            ReconcileAfterRun = LineNs & LineTx
        End If

End Function

Public Sub ClearReconciliations( _
    ByVal Reason As String)
'
'------------------------------------------------------------------------------
'                         EMPTY BOTH RECONCILIATION SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the Reconciliation and TransactionReconciliation tables and put
'   Reason in their summary cells.
'
' WHY THIS EXISTS
'   Every operation empties the outputs before it starts, so that a
'   reconciliation never outlives the run it compared.
'
' INPUTS
'   Reason
'     The text for the summary cells.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs ClearKind for each sheet.
'
' ERROR POLICY
'   A sheet whose table cannot be located is left as it is.
'
' DEPENDENCIES
'   ClearKind
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Empty both sheets
        ClearKind KIND_NS, Reason
        ClearKind KIND_TX, Reason

End Sub


'
'------------------------------------------------------------------------------
'
'                                 ONE COMPARISON
'
'------------------------------------------------------------------------------
'

Private Function ReconcileKind( _
    ByVal Kind As Long, _
    ByVal RunCompleted As Boolean) As String
'
'------------------------------------------------------------------------------
'                              RUN ONE COMPARISON
'------------------------------------------------------------------------------
' PURPOSE
'   Empty one reconciliation sheet, then fill it from its bank sheet and
'   the outputs of the run, or say why it stays empty.
'
' WHY THIS EXISTS
'   The two comparisons differ only in their sheets, names and columns.
'
' INPUTS
'   Kind
'     KIND_NS or KIND_TX.
'
'   RunCompleted
'     As ReconcileAfterRun.
'
' RETURNS
'   A line for the run message; empty when the run stopped or the bank
'   table holds no row.
'
' BEHAVIOR
'   In order: locate the reconciliation table (stop with a line when it
'   cannot be found), empty it, stop when the run did not complete, check
'   the bank table's name, headers and settings, read the bank rows (stop
'   when there are none), read the outputs, compare, write the rows, their
'   count and the summary line.
'
' ERROR POLICY
'   Every expected problem becomes the summary line and the returned line;
'   unexpected errors are raised.
'
' DEPENDENCIES
'   CORE_Reconcile: HeadersProblem, SettingsProblem, HasBankRows,
'   CompareNettingSets, CompareTransactions, SummaryText; CORE_Util:
'   GetSheet, NamedCell, TableFirstRow, TableRange, LastDataRowAny,
'   WriteBlock, FormatColumns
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
    Const PROC_NAME             As String = "M_Reconcile.ReconcileKind"

    Dim Label                   As String       'Name of the comparison in the message
    Dim ReconSheetName          As String       'Reconciliation sheet
    Dim BankSheetName           As String       'Bank sheet
    Dim BankHeaderName          As String       'Workbook name of the bank header cell
    Dim BankColumns             As Long         'Columns of the bank table
    Dim CommentColumn           As Long         'Bank comment column
    Dim SettingNames            As Variant      'Names of the scale and the two tolerances
    Dim Settings(1 To 3)        As Variant      'Their values
    Dim Problem                 As String       'Why the comparison is not run
    Dim BankHeader              As Range        'Bank header cell
    Dim BankSheet               As Worksheet    'Bank sheet
    Dim BankFirst               As Long         'First bank row
    Dim BankLast                As Long         'Last bank row with data
    Dim Bank                    As Variant      'Bank rows
    Dim Compared                As Variant      'Comparison rows
    Dim Counts()                As Long         'Counts by class
    Dim RowsWritten             As Long         'Rows written
    Dim Summary                 As String       'Summary line
    Dim SettingIndex            As Long         'Setting

'------------------------------------------------------------------------------
' SET UP THE KIND
'------------------------------------------------------------------------------
    'Sheets, names and columns of the comparison
        If Kind = KIND_NS Then
            Label = "Reconciliation"
            ReconSheetName = SH_RECON
            BankSheetName = SH_BANKNS
            BankHeaderName = NM_BN_HEADER
            BankColumns = BN_NCOLS
            CommentColumn = BN_COMMENT
            SettingNames = Array(NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL)
        Else
            Label = "Transaction reconciliation"
            ReconSheetName = SH_TXRECON
            BankSheetName = SH_BANKTX
            BankHeaderName = NM_BT_HEADER
            BankColumns = BT_NCOLS
            CommentColumn = BT_COMMENT
            SettingNames = Array(NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL)
        End If

'------------------------------------------------------------------------------
' EMPTY THE RECONCILIATION SHEET
'------------------------------------------------------------------------------
    'Without its table the comparison cannot be shown
        If TableFirstRow(ReconSheetName) = 0 Then
            ReconcileKind = Label & " not run: the workbook name " & TableHeaderName(ReconSheetName) & _
                " is missing or not in column C of " & ReconSheetName & "."
            Exit Function
        End If
    'Empty it, and stop after a stopped run: there is nothing to compare with
        If Not RunCompleted Then
            ClearKind Kind, "No reconciliation: the run stopped " & Stamp() & " (see Checks)."
            Exit Function
        End If
        ClearKind Kind, vbNullString

'------------------------------------------------------------------------------
' CHECK THE BANK TABLE AND ITS SETTINGS
'------------------------------------------------------------------------------
    'The bank header must be in column C, with the columns in their order
        Set BankHeader = NamedCell(BankHeaderName)
        If BankHeader Is Nothing Then
            Problem = "the workbook name " & BankHeaderName & " is missing"
        ElseIf BankHeader.Worksheet.Name <> BankSheetName Or BankHeader.Column <> COL_OFFSET + 1 Then
            Problem = "the workbook name " & BankHeaderName & " is not in column C of " & BankSheetName
        Else
            Set BankSheet = BankHeader.Worksheet
            Problem = CORE_Reconcile.HeadersProblem(TableRange(BankSheet, BankHeader.Row, 1, BankHeader.Row, _
                BankColumns).Value2, IIf(Kind = KIND_NS, BN_HEADERS, BT_HEADERS))
            If VBA.Len(Problem) > 0 Then
                Problem = Problem & " on " & BankSheetName
            End If
        End If
    'The scale and the tolerances must be usable
        If VBA.Len(Problem) = 0 Then
            For SettingIndex = 1 To 3
                If NamedCell(VBA.CStr(SettingNames(SettingIndex - 1))) Is Nothing Then
                    Problem = "the workbook name " & SettingNames(SettingIndex - 1) & " is missing"
                    Exit For
                End If
                Settings(SettingIndex) = NamedCell(VBA.CStr(SettingNames(SettingIndex - 1))).Value2
            Next SettingIndex
        End If
        If VBA.Len(Problem) = 0 Then
            Problem = CORE_Reconcile.SettingsProblem(Settings(1), Settings(2), Settings(3), _
                VBA.CStr(SettingNames(0)), VBA.CStr(SettingNames(1)), VBA.CStr(SettingNames(2)))
        End If
    'Say why the comparison is not run
        If VBA.Len(Problem) > 0 Then
            WriteInfo Kind, Label & " not run " & Stamp() & ": " & Problem & ".", 0
            ReconcileKind = Label & " not run: " & Problem & "."
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ THE BANK ROWS
'------------------------------------------------------------------------------
    'An empty bank table is no reconciliation
        BankFirst = BankHeader.Row + 1
        BankLast = LastDataRowAny(BankSheet, BankFirst, BankColumns, CommentColumn)
        If BankLast >= BankFirst Then
            Bank = TableRange(BankSheet, BankFirst, 1, BankLast, BankColumns).Value2
        End If
        If Not CORE_Reconcile.HasBankRows(Bank, CommentColumn) Then
            WriteInfo Kind, "No bank figures on " & BankSheetName & ": nothing to reconcile.", 0
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Compare with the outputs the run has just written
        If Kind = KIND_NS Then
            Compared = CORE_Reconcile.CompareNettingSets(Bank, BankFirst, OutputRows(SH_RESULTS, RS_NCOLS), _
                VBA.CDbl(Settings(1)), VBA.CDbl(Settings(2)), VBA.CDbl(Settings(3)), Counts)
            Summary = CORE_Reconcile.SummaryText(Counts, "netting sets", VBA.CDbl(Settings(1)), _
                VBA.CDbl(Settings(2)), VBA.CDbl(Settings(3)))
        Else
            Compared = CORE_Reconcile.CompareTransactions(Bank, BankFirst, OutputRows(SH_LEGCALC, LC_NCOLS), _
                OutputRows(SH_POSITIONS, PS_NCOLS), OutputRows(SH_RESULTS, RS_NCOLS), _
                VBA.CDbl(Settings(1)), VBA.CDbl(Settings(2)), VBA.CDbl(Settings(3)), Counts)
            Summary = CORE_Reconcile.SummaryText(Counts, "transactions", VBA.CDbl(Settings(1)), _
                VBA.CDbl(Settings(2)), VBA.CDbl(Settings(3)))
        End If

'------------------------------------------------------------------------------
' WRITE THE ROWS
'------------------------------------------------------------------------------
    'Write the rows, their formats, their count and the summary line
        If IsArray(Compared) Then
            RowsWritten = UBound(Compared, 1)
            WriteRows Kind, Compared, RowsWritten
        End If
        WriteInfo Kind, "Reconciled " & Stamp() & ": " & Summary, RowsWritten
    'Return a short line for the run message
        ReconcileKind = Label & ": figures compared " & Counts(RCN_COMPARED) & ", MATCH " & _
            Counts(RCN_MATCH) & ", DIFFERENCE " & Counts(RCN_DIFF) & "; not compared " & _
            (RowsWritten - Counts(RCN_COMPARED)) & " (see " & ReconSheetName & " and ReconSummary)."

End Function

Private Sub ClearKind( _
    ByVal Kind As Long, _
    ByVal Reason As String)
'
'------------------------------------------------------------------------------
'                         EMPTY ONE RECONCILIATION SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Show every row, empty the table, set its row count to 0 and, when
'   Reason is given, write it in the summary cell.
'
' ERROR POLICY
'   A sheet whose table cannot be located is left as it is.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetName               As String       'Reconciliation sheet
    Dim FirstRow                As Long         'First data row; 0 when not found

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Locate the table; leave a damaged sheet as it is
        SheetName = IIf(Kind = KIND_NS, SH_RECON, SH_TXRECON)
        FirstRow = TableFirstRow(SheetName)
        If FirstRow = 0 Then
            Exit Sub
        End If
    'Show the rows a filter hides, then empty the table
        ShowAllRows GetSheet(SheetName)
        ClearOutputBlock GetSheet(SheetName), FirstRow, RC_NCOLS
    'Record why it is empty
        WriteInfo Kind, Reason, 0

End Sub

Private Sub WriteRows( _
    ByVal Kind As Long, _
    ByRef Compared As Variant, _
    ByVal RowsToWrite As Long)
'
'------------------------------------------------------------------------------
'                        WRITE THE ROWS OF ONE COMPARISON
'------------------------------------------------------------------------------
' PURPOSE
'   Write the comparison rows below the header and format their columns.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetName               As String       'Reconciliation sheet
    Dim Sheet                   As Worksheet    'Its worksheet
    Dim TopRow                  As Long         'First data row

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the rows in one call and format their columns
        SheetName = IIf(Kind = KIND_NS, SH_RECON, SH_TXRECON)
        Set Sheet = GetSheet(SheetName)
        TopRow = OutputFirstRow(SheetName)
        TableRange(Sheet, TopRow, 1, TopRow + RowsToWrite - 1, RC_NCOLS).Value = Compared
        FormatColumns Sheet, TopRow, RowsToWrite, RC_FORMATS

End Sub

Private Sub WriteInfo( _
    ByVal Kind As Long, _
    ByVal Text As String, _
    ByVal RowsWritten As Long)
'
'------------------------------------------------------------------------------
'                     WRITE THE SUMMARY CELL AND THE ROW COUNT
'------------------------------------------------------------------------------
' PURPOSE
'   Write the summary line, when given, and the row count that the
'   ReconSummary formulas read.
'
' ERROR POLICY
'   A missing name is skipped.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Cell                    As Range        'A named cell

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'The summary line, when there is one
        If VBA.Len(Text) > 0 Then
            Set Cell = NamedCell(IIf(Kind = KIND_NS, NM_RC_INFO, NM_TR_INFO))
            If Not Cell Is Nothing Then
                Cell.Value = Text
            End If
        End If
    'The row count
        Set Cell = NamedCell(IIf(Kind = KIND_NS, NM_RC_ROWS, NM_TR_ROWS))
        If Not Cell Is Nothing Then
            Cell.Value = RowsWritten
        End If

End Sub

Private Function OutputRows( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long) As Variant
'
'------------------------------------------------------------------------------
'                         READ THE ROWS OF AN OUTPUT TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   The data rows of an output table as Value2; Empty when it has none.
'
' ERROR POLICY
'   Raises ERR_OUTPUT_LAYOUT through OutputFirstRow when the table cannot
'   be located: the run has just written it.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet                   As Worksheet    'Output sheet
    Dim FirstRow                As Long         'First data row
    Dim LastRow                 As Long         'Last row with data

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read from the first data row to the last row with data
        Set Sheet = GetSheet(SheetName)
        FirstRow = OutputFirstRow(SheetName)
        LastRow = LastDataRowAny(Sheet, FirstRow, ColumnCount, 0)
        If LastRow >= FirstRow Then
            OutputRows = TableRange(Sheet, FirstRow, 1, LastRow, ColumnCount).Value2
        End If

End Function

Private Sub ShowAllRows( _
    ByVal Sheet As Worksheet)
'
'------------------------------------------------------------------------------
'                         SHOW THE ROWS A FILTER HIDES
'------------------------------------------------------------------------------
' PURPOSE
'   Clear the filter criteria of a sheet, keeping its filter buttons, so
'   that the rows written next are all shown.
'
' ERROR POLICY
'   Best effort: a sheet without a filter, or a host that cannot show the
'   rows, is left as it is.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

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

Private Function Stamp() As String
'
'------------------------------------------------------------------------------
'                              THE TIME OF NOW
'------------------------------------------------------------------------------
' PURPOSE
'   The date and time for the summary cells.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'As the run summary on Results writes it
        Stamp = VBA.Format$(VBA.Now, "yyyy-mm-dd hh:mm:ss")

End Function
