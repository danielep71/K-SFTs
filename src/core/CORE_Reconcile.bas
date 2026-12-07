Attribute VB_Name = "CORE_Reconcile"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Reconcile
'------------------------------------------------------------------------------
' PURPOSE
'   Compare figures supplied from outside (a bank's file, another
'   implementation) with the calculator's, one figure at a time: per
'   netting set against Results, and per transaction against LegCalc and
'   Positions. Every figure compared, and every item that cannot be
'   compared, gets exactly one result class with the reason.
'
' WHY THIS EXISTS
'   An external figure is a reference, not a validation: agreement shows
'   that two implementations give the same number, not that either is
'   right. The comparison needs one documented rule for matching, scaling
'   and tolerances, kept apart from the sheets so that it can be tested on
'   arrays alone.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Items are matched by ID, ignoring case and surrounding spaces. Bank
'   amounts are multiplied by the amount scale; N, a count, is not scaled.
'     difference          = |calculator - bank|
'     relative difference = (calculator - bank) / |bank|, with its sign;
'                           blank when the bank figure is 0
'     MATCH               : difference <= absolute tolerance, or
'                           |relative difference| <= relative tolerance
'   N matches only when equal or within the relative tolerance. A blank
'   bank figure is not compared, never read as zero.
'
' ERROR POLICY
'   An unusable bank row or figure is a result (INVALID INPUT), not a VBA
'   error. Unexpected errors are raised to the caller.
'
' DEPENDENCIES
'   CORE_Config for the column layout, the result classes and the workbook
'   names of the settings; CORE_Util for text conversion and the Collection
'   index (SafeStr, UTxt, KeyIndex, KeyAdd).
'
' NOTES
'   The calculator side is read from what the engine wrote on Results,
'   LegCalc and Positions, so that the comparison is with the figures the
'   user sees.
'
' PUBLIC SURFACE
'   None outside this VBA project. CompareNettingSets, CompareTransactions,
'   TransactionFigures, HasBankRows, SettingsProblem, HeadersProblem and
'   SummaryText, with the RCN_ count indexes, are Public for M_Reconcile
'   and the tests; Option Private Module keeps them off the supported
'   external surface.
'
' STATE OWNERSHIP
'   None. Every procedure works on its arguments only and touches no
'   workbook: M_Reconcile reads the sheets and writes the rows.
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
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    'Positions in the counts array that CompareNettingSets and
    'CompareTransactions fill; a count that does not apply stays 0
    Public Const RCN_SETS       As Long = 1     'Distinct IDs in the bank file
    Public Const RCN_COMPARED   As Long = 2     'Figures compared
    Public Const RCN_MATCH      As Long = 3     'Figures within a tolerance
    Public Const RCN_DIFF       As Long = 4     'Figures outside both tolerances
    Public Const RCN_MISSING    As Long = 5     'Bank IDs the calculator does not have
    Public Const RCN_NOTINBANK  As Long = 6     'Calculator IDs not in the bank file
    Public Const RCN_DUPLICATE  As Long = 7     'Bank rows of an ID listed more than once
    Public Const RCN_WITHHELD   As Long = 8     'Items of a netting set not VALID on Results
    Public Const RCN_EXCLUDED   As Long = 9     'Transactions whose legs are all excluded
    Public Const RCN_INVALID    As Long = 10    'Unusable bank rows and figures
    Public Const RCN_NA         As Long = 11    'Bank figures with no calculator figure
    Public Const RCN_COUNT      As Long = 11    'Number of counts

    'Columns of the calculator table each comparison builds: the ID, what
    'the third output column shows, the status, why an item is excluded or a
    'figure is not available, then the figures in the order of the bank
    'columns
    Public Const CT_ID          As Long = 1     'NettingSetID or TransactionID
    Public Const CT_CONTEXT     As Long = 2     'MNA flag, or the netting set of a transaction
    Public Const CT_STATUS      As Long = 3     'VALID, EXCLUDED or the netting-set status
    Public Const CT_NOTE        As Long = 4     'Why the item is excluded
    Public Const CT_NAREASON    As Long = 5     'Why a figure the bank gives is not available
    Public Const CT_FIRST       As Long = 6     'First figure

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'What is compared
    Private Const KIND_NS       As Long = 1     'Netting sets against Results
    Private Const KIND_TX       As Long = 2     'Transactions against LegCalc and Positions

    'The figures of each kind, in the order of the bank columns. A figure in
    'NS_COUNTS is a count: not scaled, and only the relative tolerance
    'applies; the list holds 0-based positions
    Private Const NS_MEASURES   As String = "Sum E (lent)|Sum C (received)|Net exposure|Gross exposure|" & _
        "N (issues)|0.4 x net|0.6 x gross / sqrt(N)|FX term|E* (EAD)"     'Netting-set figures
    Private Const NS_COUNTS     As String = "|4|"                           'N (issues)
    Private Const NS_MEASURE_N  As Long = 9                                 'Netting-set figures compared
    Private Const TX_MEASURES   As String = "Lent / posted (E)|Received / held (C)|E x (1 + H)|" & _
        "C x (1 - H - Hfx)|E* (transaction)"                                'Transaction figures
    Private Const TX_MEASURE_N  As Long = 5                                 'Transaction figures compared

    'Results columns read: the ID, the MNA flag, the first figure (Sum E,
    'then the eight that follow in the order of NS_MEASURES) and the status
    Private Const RS_COL_ID     As Long = 1     'NettingSetID, or TOTAL CRR
    Private Const RS_COL_MNA    As Long = 4     'Y or N; blank on a TOTAL row
    Private Const RS_COL_FIRST  As Long = 10    'Sum E (lent)
    Private Const RS_COL_STATUS As Long = 24    'Status

    'LegCalc columns read
    Private Const LC_COL_TX     As Long = 2     'TransactionID
    Private Const LC_COL_NS     As Long = 3     'NettingSetID
    Private Const LC_COL_STATUS As Long = 4     'OK, EXCLUDED or NOT RECOGNISED
    Private Const LC_COL_SIDE   As Long = 6     'LENT or RECEIVED
    Private Const LC_COL_VALUE  As Long = 11    'Value, reporting currency
    Private Const LC_COL_MSG    As Long = 20    'Messages

    'Positions columns read
    Private Const PS_COL_KIND   As Long = 2     'ISSUE, CURRENCY or TRANSACTION
    Private Const PS_COL_POS    As Long = 3     'The TransactionID of a TRANSACTION row
    Private Const PS_COL_EH     As Long = 16    'E x (1 + H)
    Private Const PS_COL_CH     As Long = 17    'C x (1 - H - Hfx)
    Private Const PS_COL_ESTAR  As Long = 18    'E* (transaction)


'
'------------------------------------------------------------------------------
'
'                                 COMPARISON
'
'------------------------------------------------------------------------------
'

Public Function CompareNettingSets( _
    ByVal Bank As Variant, _
    ByVal BankFirstRow As Long, _
    ByVal Results As Variant, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double, _
    ByRef Counts() As Long) As Variant
'
'------------------------------------------------------------------------------
'                   COMPARE THE BANK NETTING SETS WITH RESULTS
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the bank's netting-set figures with the Results rows and
'   return the Reconciliation rows.
'
' WHY THIS EXISTS
'   The entry point of the netting-set comparison for M_Reconcile and the
'   tests.
'
' INPUTS
'   Bank
'     The BankNettingSets rows, (row, 1 To BN_NCOLS), as Value2; Empty
'     when there are none.
'
'   BankFirstRow
'     The sheet row of the first bank row, for the Bank row column.
'
'   Results
'     The Results rows, (row, 1 To RS_NCOLS) or wider; Empty when there
'     are none. The TOTAL rows are skipped.
'
'   ScaleFactor
'     Units per bank amount, greater than zero.
'
'   AbsTolerance, RelTolerance
'     The tolerances, zero or more.
'
'   Counts
'     Receives the counts, (1 To RCN_COUNT).
'
' RETURNS
'   The rows, (row, 1 To RC_NCOLS); Empty when there are none.
'
' BEHAVIOR
'   Builds the calculator table from Results (NettingSetFigures), then
'   compares it with the bank rows (CompareTable): first the bank rows in
'   their order, then one row for each Results netting set that is not in
'   the bank file.
'
' ERROR POLICY
'   Raises nothing for a bank value; unexpected errors reach the caller.
'
' DEPENDENCIES
'   NettingSetFigures, CompareTable
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Compare the bank rows with the netting sets of Results
        CompareNettingSets = CompareTable(KIND_NS, Bank, BankFirstRow, NettingSetFigures(Results), _
            ScaleFactor, AbsTolerance, RelTolerance, Counts)

End Function

Public Function CompareTransactions( _
    ByVal Bank As Variant, _
    ByVal BankFirstRow As Long, _
    ByVal Legs As Variant, _
    ByVal Positions As Variant, _
    ByVal Results As Variant, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double, _
    ByRef Counts() As Long) As Variant
'
'------------------------------------------------------------------------------
'               COMPARE THE BANK TRANSACTIONS WITH THE CALCULATOR
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the bank's transaction figures with the calculator's and
'   return the TransactionReconciliation rows.
'
' WHY THIS EXISTS
'   The entry point of the transaction comparison for M_Reconcile and the
'   tests.
'
' INPUTS
'   Bank
'     The BankTransactions rows, (row, 1 To BT_NCOLS), as Value2; Empty
'     when there are none.
'
'   Legs, Positions, Results
'     The LegCalc, Positions and Results rows; Empty when there are none.
'
'   BankFirstRow, ScaleFactor, AbsTolerance, RelTolerance, Counts
'     As CompareNettingSets.
'
' RETURNS
'   The rows, (row, 1 To RC_NCOLS); Empty when there are none.
'
' BEHAVIOR
'   Builds the calculator table (TransactionFigures), then compares it
'   with the bank rows (CompareTable), in the layout of
'   CompareNettingSets; the third column is the calculator's netting set.
'
' ERROR POLICY
'   As CompareNettingSets.
'
' DEPENDENCIES
'   TransactionFigures, CompareTable
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Compare the bank rows with the transactions of the calculator
        CompareTransactions = CompareTable(KIND_TX, Bank, BankFirstRow, _
            TransactionFigures(Legs, Positions, Results), ScaleFactor, AbsTolerance, RelTolerance, Counts)

End Function

Public Function TransactionFigures( _
    ByVal Legs As Variant, _
    ByVal Positions As Variant, _
    ByVal Results As Variant) As Variant
'
'------------------------------------------------------------------------------
'                   BUILD THE CALCULATOR FIGURES PER TRANSACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Gather, for every transaction on LegCalc, the figures the calculator
'   shows for it: E and C from its legs, and E x (1 + H), C x (1 - H -
'   Hfx) and E* from its Positions row.
'
' WHY THIS EXISTS
'   No output sheet holds one row per transaction for every netting set:
'   LegCalc holds the legs, and Positions holds a transaction row only
'   for a VALID netting set without netting.
'
' INPUTS
'   Legs
'     The LegCalc rows, (row, 1 To LC_NCOLS); Empty when there are none.
'
'   Positions
'     The Positions rows, (row, 1 To PS_NCOLS); Empty when there are
'     none.
'
'   Results
'     The Results rows, for the status of each netting set; Empty when
'     there are none.
'
' RETURNS
'   One row per TransactionID, in the order of its first leg, (row, 1 To
'   CT_FIRST + 4); Empty when LegCalc holds no transaction.
'
' BEHAVIOR
'   - E sums the Value of the OK legs LENT, C of the OK legs RECEIVED: a
'     leg NOT RECOGNISED is not in C, as in the engine
'   - status EXCLUDED when every leg is EXCLUDED, with the first message;
'     otherwise the status of the netting set on Results, VALID or the
'     reason it is withheld; EXCLUDED when the netting set is not there
'   - figures only for a VALID transaction; the three Positions figures
'     only when Positions has its row, which is the case without netting
'
' ERROR POLICY
'   Raises nothing for a cell value.
'
' DEPENDENCIES
'   CORE_Util: SafeStr, UTxt, KeyIndex, KeyAdd
'
' NOTES
'   Public so that the tests can check the table on its own.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Reconcile.TransactionFigures"

    Dim SetStatus               As Collection   'NettingSetID to Results row
    Dim TxIndex                 As Collection   'TransactionID to table row
    Dim PosIndex                As Collection   'TransactionID to Positions row
    Dim Table()                 As Variant      'Rows being built
    Dim AllExcluded()           As Boolean      'Every leg so far EXCLUDED
    Dim SumE()                  As Double       'Value of the OK legs LENT
    Dim SumC()                  As Double       'Value of the OK legs RECEIVED
    Dim TxCount                 As Long         'Transactions found
    Dim LegRow                  As Long         'LegCalc row
    Dim RowIndex                As Long         'Table, Results or Positions row
    Dim TxId                    As String       'TransactionID, as written
    Dim SetRow                  As Long         'Results row of the netting set
    Dim Status                  As String       'Status of the transaction
    Dim PosRow                  As Long         'Positions row of the transaction

'------------------------------------------------------------------------------
' INDEX RESULTS AND POSITIONS
'------------------------------------------------------------------------------
    'Index the netting sets of Results, skipping the TOTAL rows
        Set SetStatus = New Collection
        For RowIndex = 1 To RowCount(Results)
            If Not IsTotalRow(Results, RowIndex) Then
                If KeyIndex(SetStatus, SafeStr(Results(RowIndex, RS_COL_ID))) = 0 Then
                    KeyAdd SetStatus, SafeStr(Results(RowIndex, RS_COL_ID)), RowIndex
                End If
            End If
        Next RowIndex
    'Index the transaction rows of Positions
        Set PosIndex = New Collection
        For RowIndex = 1 To RowCount(Positions)
            If UTxt(Positions(RowIndex, PS_COL_KIND)) = PK_TRANSACTION Then
                If KeyIndex(PosIndex, SafeStr(Positions(RowIndex, PS_COL_POS))) = 0 Then
                    KeyAdd PosIndex, SafeStr(Positions(RowIndex, PS_COL_POS)), RowIndex
                End If
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' GATHER THE LEGS
'------------------------------------------------------------------------------
    'Nothing to gather without legs
        If RowCount(Legs) = 0 Then
            Exit Function
        End If
    'Allow one table row per leg at most
        ReDim Table(1 To RowCount(Legs), 1 To CT_FIRST + TX_MEASURE_N - 1)
        ReDim AllExcluded(1 To RowCount(Legs))
        ReDim SumE(1 To RowCount(Legs))
        ReDim SumC(1 To RowCount(Legs))
        Set TxIndex = New Collection
    'Add each leg to its transaction, opening the transaction at its first leg
        For LegRow = 1 To RowCount(Legs)
            TxId = SafeStr(Legs(LegRow, LC_COL_TX))
            If VBA.Len(TxId) > 0 Then
                RowIndex = KeyIndex(TxIndex, TxId)
                If RowIndex = 0 Then
                    TxCount = TxCount + 1
                    RowIndex = TxCount
                    KeyAdd TxIndex, TxId, RowIndex
                    Table(RowIndex, CT_ID) = TxId
                    AllExcluded(RowIndex) = True
                End If
                If VBA.Len(SafeStr(Table(RowIndex, CT_CONTEXT))) = 0 Then
                    Table(RowIndex, CT_CONTEXT) = SafeStr(Legs(LegRow, LC_COL_NS))
                End If
                Select Case UTxt(Legs(LegRow, LC_COL_STATUS))
                    Case LS_EXCLUDED
                        If VBA.Len(SafeStr(Table(RowIndex, CT_NOTE))) = 0 Then
                            Table(RowIndex, CT_NOTE) = SafeStr(Legs(LegRow, LC_COL_MSG))
                        End If
                    Case LS_OK
                        AllExcluded(RowIndex) = False
                        If UTxt(Legs(LegRow, LC_COL_SIDE)) = SD_LENT Then
                            SumE(RowIndex) = SumE(RowIndex) + NumberOf(Legs(LegRow, LC_COL_VALUE))
                        ElseIf UTxt(Legs(LegRow, LC_COL_SIDE)) = SD_RECEIVED Then
                            SumC(RowIndex) = SumC(RowIndex) + NumberOf(Legs(LegRow, LC_COL_VALUE))
                        End If
                    Case Else
                        AllExcluded(RowIndex) = False
                End Select
            End If
        Next LegRow
    'Nothing to return without a transaction
        If TxCount = 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' SET THE STATUS AND THE FIGURES
'------------------------------------------------------------------------------
    'Give each transaction its status, and its figures when it is VALID
        For RowIndex = 1 To TxCount
            SetRow = KeyIndex(SetStatus, SafeStr(Table(RowIndex, CT_CONTEXT)))
            If AllExcluded(RowIndex) Then
                Status = LS_EXCLUDED
                Table(RowIndex, CT_NOTE) = "Every leg is EXCLUDED on LegCalc: " & _
                    SafeStr(Table(RowIndex, CT_NOTE))
            ElseIf SetRow = 0 Then
                Status = LS_EXCLUDED
                Table(RowIndex, CT_NOTE) = "Its netting set is not on Results."
            Else
                Status = SafeStr(Results(SetRow, RS_COL_STATUS))
                Table(RowIndex, CT_NOTE) = Empty
            End If
            Table(RowIndex, CT_STATUS) = Status
            If Status = "VALID" Then
                Table(RowIndex, CT_FIRST) = SumE(RowIndex)
                Table(RowIndex, CT_FIRST + 1) = SumC(RowIndex)
                PosRow = KeyIndex(PosIndex, SafeStr(Table(RowIndex, CT_ID)))
                If PosRow > 0 Then
                    Table(RowIndex, CT_FIRST + 2) = NumberOrEmpty(Positions(PosRow, PS_COL_EH))
                    Table(RowIndex, CT_FIRST + 3) = NumberOrEmpty(Positions(PosRow, PS_COL_CH))
                    Table(RowIndex, CT_FIRST + 4) = NumberOrEmpty(Positions(PosRow, PS_COL_ESTAR))
                Else
                    Table(RowIndex, CT_NAREASON) = "the transaction is netted under a master netting " & _
                        "agreement, and the calculator has no haircut figures or E* per transaction"
                End If
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN THE ROWS FILLED
'------------------------------------------------------------------------------
    'Return the transactions found
        TransactionFigures = TrimRows(Table, TxCount, CT_FIRST + TX_MEASURE_N - 1)

End Function

Private Function NettingSetFigures( _
    ByVal Results As Variant) As Variant
'
'------------------------------------------------------------------------------
'                  BUILD THE CALCULATOR FIGURES PER NETTING SET
'------------------------------------------------------------------------------
' PURPOSE
'   Copy the netting sets of Results into the calculator table: ID, MNA
'   flag, status and the nine figures of columns 10 to 18.
'
' RETURNS
'   (row, 1 To CT_FIRST + 8); Empty when Results holds no netting set.
'
' NOTES
'   Without netting Results shows no net or gross exposure, N or netting
'   terms: the reason a bank figure for them is not compared.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Table()                 As Variant      'Rows being built
    Dim SetCount                As Long         'Netting sets copied
    Dim RowIndex                As Long         'Results row
    Dim Measure                 As Long         'Figure, 0-based

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Nothing to copy without rows
        If RowCount(Results) = 0 Then
            Exit Function
        End If
    'Copy every netting-set row; a TOTAL row is not a netting set
        ReDim Table(1 To RowCount(Results), 1 To CT_FIRST + NS_MEASURE_N - 1)
        For RowIndex = 1 To RowCount(Results)
            If Not IsTotalRow(Results, RowIndex) And VBA.Len(SafeStr(Results(RowIndex, RS_COL_ID))) > 0 Then
                SetCount = SetCount + 1
                Table(SetCount, CT_ID) = SafeStr(Results(RowIndex, RS_COL_ID))
                Table(SetCount, CT_CONTEXT) = UTxt(Results(RowIndex, RS_COL_MNA))
                Table(SetCount, CT_STATUS) = SafeStr(Results(RowIndex, RS_COL_STATUS))
                If UTxt(Results(RowIndex, RS_COL_MNA)) = "N" Then
                    Table(SetCount, CT_NAREASON) = "the netting set has no master netting agreement, " & _
                        "and Results shows no netting terms for it"
                End If
                For Measure = 0 To NS_MEASURE_N - 1
                    Table(SetCount, CT_FIRST + Measure) = NumberOrEmpty(Results(RowIndex, RS_COL_FIRST + Measure))
                Next Measure
            End If
        Next RowIndex
    'Return the netting sets copied
        If SetCount > 0 Then
            NettingSetFigures = TrimRows(Table, SetCount, CT_FIRST + NS_MEASURE_N - 1)
        End If

End Function

Private Function CompareTable( _
    ByVal Kind As Long, _
    ByRef Bank As Variant, _
    ByVal BankFirstRow As Long, _
    ByRef Calc As Variant, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double, _
    ByRef Counts() As Long) As Variant
'
'------------------------------------------------------------------------------
'                     COMPARE THE BANK ROWS WITH THE CALCULATOR
'------------------------------------------------------------------------------
' PURPOSE
'   The comparison behind CompareNettingSets and CompareTransactions:
'   index the calculator rows by ID, count the bank IDs, classify each
'   bank row, then list the calculator rows that are not in the bank file.
'
' INPUTS
'   Kind
'     KIND_NS or KIND_TX.
'
'   Calc
'     The calculator table (CT_ columns); Empty when there is none.
'
'   The other arguments as CompareNettingSets.
'
' RETURNS
'   The rows, (row, 1 To RC_NCOLS); Empty when there are none.
'
' BEHAVIOR
'   One reason per bank row, in this order: no ID, ID listed more than
'   once, ID not in the calculator, netting set of a transaction other
'   than the calculator's, transaction EXCLUDED, netting set not VALID;
'   otherwise one row per figure entered (CompareFigures).
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Reconcile.CompareTable"

    Dim CalcIndex               As Collection   'Calculator ID to calculator row
    Dim CalcUsed()              As Boolean      'The calculator row is in the bank file
    Dim BankIndex               As Collection   'Bank ID to position in BankTimes
    Dim BankTimes()             As Long         'Bank rows of each distinct ID
    Dim Measures()              As String       'Names of the figures
    Dim MeasureCount            As Long         'Figures per row
    Dim FirstColumn             As Long         'Bank column of the first figure
    Dim CommentColumn           As Long         'Bank comment column
    Dim IdName                  As String       'Header of the ID column
    Dim BankSheetName           As String       'Bank sheet, for the notes
    Dim CalcSheetName           As String       'Calculator sheet, for the notes
    Dim OutRows()               As Variant      'Rows being built
    Dim OutCount                As Long         'Rows filled
    Dim BankRow                 As Long         'Bank row
    Dim CalcRow                 As Long         'Calculator row
    Dim Position                As Long         'Position of an ID
    Dim RowId                   As String       'ID as entered, trimmed
    Dim SheetRow                As Long         'Sheet row of the bank row
    Dim Context                 As String       'Third output column
    Dim Status                  As String       'Calculator status
    Dim BankSet                 As String       'Netting set given by the bank for a transaction
    Dim LastFigure              As Long         'Bank column of E*

'------------------------------------------------------------------------------
' SET UP THE KIND
'------------------------------------------------------------------------------
    'Columns, figures and names of the comparison
        ReDim Counts(1 To RCN_COUNT)
        If Kind = KIND_NS Then
            Measures = VBA.Split(NS_MEASURES, "|")
            MeasureCount = NS_MEASURE_N
            FirstColumn = BN_FIRST
            CommentColumn = BN_COMMENT
            IdName = "NettingSetID"
            BankSheetName = SH_BANKNS
            CalcSheetName = SH_RESULTS
        Else
            Measures = VBA.Split(TX_MEASURES, "|")
            MeasureCount = TX_MEASURE_N
            FirstColumn = BT_FIRST
            CommentColumn = BT_COMMENT
            IdName = "TransactionID"
            BankSheetName = SH_BANKTX
            CalcSheetName = SH_LEGCALC
        End If
        LastFigure = FirstColumn + MeasureCount - 1

'------------------------------------------------------------------------------
' INDEX THE CALCULATOR ROWS
'------------------------------------------------------------------------------
    'The calculator IDs are unique: Results and TransactionFigures make them so
        Set CalcIndex = New Collection
        If RowCount(Calc) > 0 Then
            ReDim CalcUsed(1 To RowCount(Calc))
        End If
        For CalcRow = 1 To RowCount(Calc)
            If KeyIndex(CalcIndex, SafeStr(Calc(CalcRow, CT_ID))) = 0 Then
                KeyAdd CalcIndex, SafeStr(Calc(CalcRow, CT_ID)), CalcRow
            End If
        Next CalcRow

'------------------------------------------------------------------------------
' COUNT THE BANK IDS
'------------------------------------------------------------------------------
    'An ID listed twice is not compared at all: which row is the bank's
    'figure cannot be told
        Set BankIndex = New Collection
        If RowCount(Bank) > 0 Then
            ReDim BankTimes(1 To RowCount(Bank))
        End If
        For BankRow = 1 To RowCount(Bank)
            If BankRowHasData(Bank, BankRow, CommentColumn) Then
                RowId = SafeStr(Bank(BankRow, 1))
                If VBA.Len(RowId) > 0 Then
                    Position = KeyIndex(BankIndex, RowId)
                    If Position = 0 Then
                        Position = BankIndex.Count + 1
                        KeyAdd BankIndex, RowId, Position
                    End If
                    BankTimes(Position) = BankTimes(Position) + 1
                End If
            End If
        Next BankRow
        Counts(RCN_SETS) = BankIndex.Count

'------------------------------------------------------------------------------
' CLASSIFY THE BANK ROWS
'------------------------------------------------------------------------------
    'At most one row per figure for each bank row, plus one per calculator row
        ReDim OutRows(1 To RowCount(Bank) * MeasureCount + RowCount(Calc) + 1, 1 To RC_NCOLS)
        For BankRow = 1 To RowCount(Bank)
            If BankRowHasData(Bank, BankRow, CommentColumn) Then
                RowId = SafeStr(Bank(BankRow, 1))
                SheetRow = BankFirstRow + BankRow - 1
                CalcRow = 0
                Context = vbNullString
                Status = vbNullString
                If VBA.Len(RowId) > 0 Then
                    CalcRow = KeyIndex(CalcIndex, RowId)
                End If
                If CalcRow > 0 Then
                    CalcUsed(CalcRow) = True
                    Context = SafeStr(Calc(CalcRow, CT_CONTEXT))
                    Status = SafeStr(Calc(CalcRow, CT_STATUS))
                End If
                BankSet = vbNullString
                If Kind = KIND_TX Then
                    BankSet = SafeStr(Bank(BankRow, BT_NS))
                End If
                If VBA.Len(RowId) = 0 Then
                    AddRow OutRows, OutCount, vbNullString, SheetRow, BankSet, vbNullString, vbNullString, _
                        Empty, Empty, RES_INVALID, IdName & " missing: the row is not compared."
                    Counts(RCN_INVALID) = Counts(RCN_INVALID) + 1
                ElseIf BankTimes(KeyIndex(BankIndex, RowId)) > 1 Then
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, vbNullString, Empty, Empty, _
                        RES_DUPLICATE, "Listed " & BankTimes(KeyIndex(BankIndex, RowId)) & " times on " & _
                        BankSheetName & ": none of its rows is compared."
                    Counts(RCN_DUPLICATE) = Counts(RCN_DUPLICATE) + 1
                ElseIf CalcRow = 0 Then
                    AddRow OutRows, OutCount, RowId, SheetRow, BankSet, vbNullString, Measures(MeasureCount - 1), _
                        BankAmount(Bank(BankRow, LastFigure), ScaleFactor), Empty, RES_MISSING, _
                        "No " & IIf(Kind = KIND_NS, "netting set", "transaction") & " with this ID on " & _
                        CalcSheetName & "."
                    Counts(RCN_MISSING) = Counts(RCN_MISSING) + 1
                ElseIf VBA.Len(BankSet) > 0 And VBA.StrComp(BankSet, Context, vbTextCompare) <> 0 Then
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, vbNullString, Empty, Empty, _
                        RES_INVALID, "NettingSetID " & BankSet & " on the bank row, " & Context & _
                        " on LegCalc: the transaction is not compared."
                    Counts(RCN_INVALID) = Counts(RCN_INVALID) + 1
                ElseIf Status = LS_EXCLUDED Then
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, vbNullString, Empty, Empty, _
                        RES_EXCLUDED, VBA.Left$(SafeStr(Calc(CalcRow, CT_NOTE)), 250)
                    Counts(RCN_EXCLUDED) = Counts(RCN_EXCLUDED) + 1
                ElseIf Status <> "VALID" Then
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, vbNullString, Empty, Empty, _
                        RES_WITHHELD, "The netting set is not VALID on Results, so it has no figures: see " & _
                        "its status and the Checks sheet."
                    Counts(RCN_WITHHELD) = Counts(RCN_WITHHELD) + 1
                Else
                    CompareFigures Bank, BankRow, FirstColumn, Measures, MeasureCount, Kind, RowId, SheetRow, _
                        Calc, CalcRow, ScaleFactor, AbsTolerance, RelTolerance, OutRows, OutCount, Counts
                End If
            End If
        Next BankRow

'------------------------------------------------------------------------------
' LIST THE CALCULATOR ROWS NOT IN THE BANK FILE
'------------------------------------------------------------------------------
    'Only when the bank file holds a row: an empty file is no reconciliation
        If Counts(RCN_SETS) > 0 Or OutCount > 0 Then
            For CalcRow = 1 To RowCount(Calc)
                If Not CalcUsed(CalcRow) Then
                    AddRow OutRows, OutCount, SafeStr(Calc(CalcRow, CT_ID)), Empty, _
                        SafeStr(Calc(CalcRow, CT_CONTEXT)), SafeStr(Calc(CalcRow, CT_STATUS)), _
                        Measures(MeasureCount - 1), Empty, Calc(CalcRow, CT_FIRST + MeasureCount - 1), _
                        RES_NOTINBANK, "No row for this " & IIf(Kind = KIND_NS, "netting set", "transaction") & _
                        " on " & BankSheetName & "."
                    Counts(RCN_NOTINBANK) = Counts(RCN_NOTINBANK) + 1
                End If
            Next CalcRow
        End If

'------------------------------------------------------------------------------
' RETURN THE ROWS FILLED
'------------------------------------------------------------------------------
    'Return the rows, or Empty when there are none
        If OutCount > 0 Then
            CompareTable = TrimRows(OutRows, OutCount, RC_NCOLS)
        End If

End Function

Private Sub CompareFigures( _
    ByRef Bank As Variant, _
    ByVal BankRow As Long, _
    ByVal FirstColumn As Long, _
    ByRef Measures() As String, _
    ByVal MeasureCount As Long, _
    ByVal Kind As Long, _
    ByVal RowId As String, _
    ByVal SheetRow As Long, _
    ByRef Calc As Variant, _
    ByVal CalcRow As Long, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double, _
    ByRef OutRows() As Variant, _
    ByRef OutCount As Long, _
    ByRef Counts() As Long)
'
'------------------------------------------------------------------------------
'                       COMPARE THE FIGURES OF ONE BANK ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Add one row per figure entered on a bank row: INVALID INPUT when it is
'   not a number, NOT APPLICABLE when the calculator has no such figure,
'   otherwise MATCH or DIFFERENCE. A row with no figure gets one INVALID
'   INPUT row.
'
' BEHAVIOR
'   A blank figure is skipped. An amount is multiplied by the scale; N is
'   not, and matches only when equal or within the relative tolerance.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Context                 As String       'Third output column
    Dim Status                  As String       'Calculator status
    Dim Measure                 As Long         'Figure, 0-based
    Dim BankCell                As Variant      'Bank figure as entered
    Dim CalcCell                As Variant      'Calculator figure
    Dim IsCount                 As Boolean      'Not scaled; relative tolerance only
    Dim BankValue               As Double       'Bank figure, in units for an amount
    Dim CalcValue               As Double       'Calculator figure
    Dim Difference              As Double       'Calculator less bank
    Dim RelativeDifference      As Variant      'Difference over |bank|; Empty when the bank figure is 0
    Dim IsMatch                 As Boolean      'Within a tolerance
    Dim Entered                 As Long         'Figures entered on the row
    Dim Reason                  As String       'Why a figure is not available

'------------------------------------------------------------------------------
' COMPARE EACH FIGURE ENTERED
'------------------------------------------------------------------------------
    'What every output row of this bank row repeats
        Context = SafeStr(Calc(CalcRow, CT_CONTEXT))
        Status = SafeStr(Calc(CalcRow, CT_STATUS))
    'Classify each figure the bank entered
        For Measure = 0 To MeasureCount - 1
            BankCell = Bank(BankRow, FirstColumn + Measure)
            If Not IsBlankBankCell(BankCell) Then
                Entered = Entered + 1
                CalcCell = Calc(CalcRow, CT_FIRST + Measure)
                IsCount = (Kind = KIND_NS And VBA.InStr(1, NS_COUNTS, "|" & Measure & "|", vbBinaryCompare) > 0)
                If Not IsNumberValue(BankCell) Then
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, Measures(Measure), Empty, Empty, _
                        RES_INVALID, "Not a number: " & DescribeValue(BankCell) & "."
                    Counts(RCN_INVALID) = Counts(RCN_INVALID) + 1
                ElseIf Not IsNumberValue(CalcCell) Then
                    Reason = SafeStr(Calc(CalcRow, CT_NAREASON))
                    If VBA.Len(Reason) = 0 Then
                        Reason = "the calculator shows no " & Measures(Measure) & " for this row"
                    End If
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, Measures(Measure), _
                        BankFigure(BankCell, IsCount, ScaleFactor), Empty, RES_NA, _
                        "Not compared: " & Reason & "."
                    Counts(RCN_NA) = Counts(RCN_NA) + 1
                Else
                    BankValue = BankFigure(BankCell, IsCount, ScaleFactor)
                    CalcValue = VBA.CDbl(CalcCell)
                    Difference = CalcValue - BankValue
                    If BankValue <> 0# Then
                        RelativeDifference = Difference / VBA.Abs(BankValue)
                    Else
                        RelativeDifference = Empty
                    End If
                'A count matches only when equal or within the relative
                'tolerance: the absolute tolerance is for amounts
                    If IsCount Then
                        IsMatch = (Difference = 0#)
                    Else
                        IsMatch = (VBA.Abs(Difference) <= AbsTolerance)
                    End If
                    If Not IsEmpty(RelativeDifference) Then
                        IsMatch = IsMatch Or (VBA.Abs(RelativeDifference) <= RelTolerance)
                    End If
                    AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, Measures(Measure), BankValue, _
                        CalcValue, IIf(IsMatch, RES_MATCH, RES_DIFF), vbNullString, VBA.Abs(Difference), _
                        RelativeDifference
                    Counts(RCN_COMPARED) = Counts(RCN_COMPARED) + 1
                    If IsMatch Then
                        Counts(RCN_MATCH) = Counts(RCN_MATCH) + 1
                    Else
                        Counts(RCN_DIFF) = Counts(RCN_DIFF) + 1
                    End If
                End If
            End If
        Next Measure
    'A row with an ID and nothing else
        If Entered = 0 Then
            AddRow OutRows, OutCount, RowId, SheetRow, Context, Status, vbNullString, Empty, Empty, _
                RES_INVALID, "No bank figure entered on the row."
            Counts(RCN_INVALID) = Counts(RCN_INVALID) + 1
        End If

End Sub


'
'------------------------------------------------------------------------------
'
'                             SETTINGS AND HEADERS
'
'------------------------------------------------------------------------------
'

Public Function HasBankRows( _
    ByVal Bank As Variant, _
    ByVal CommentColumn As Long) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER A BANK TABLE HAS ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether the bank rows hold any value before the comment column.
'
' WHY THIS EXISTS
'   An empty bank table means no reconciliation, rather than every
'   calculator item NOT IN BANK FILE.
'
' INPUTS
'   Bank
'     The bank rows as read; Empty when there are none.
'
'   CommentColumn
'     BN_COMMENT or BT_COMMENT.
'
' RETURNS
'   True when a row holds a value outside its comment.
'
' BEHAVIOR
'   Stops at the first row with data.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   BankRowHasData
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
    Dim BankRow                 As Long         'Bank row

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Stop at the first row with data
        For BankRow = 1 To RowCount(Bank)
            If BankRowHasData(Bank, BankRow, CommentColumn) Then
                HasBankRows = True
                Exit Function
            End If
        Next BankRow

End Function

Public Function SettingsProblem( _
    ByVal ScaleValue As Variant, _
    ByVal AbsToleranceValue As Variant, _
    ByVal RelToleranceValue As Variant, _
    ByVal ScaleName As String, _
    ByVal AbsToleranceName As String, _
    ByVal RelToleranceName As String) As String
'
'------------------------------------------------------------------------------
'                      CHECK THE SCALE AND THE TOLERANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Check the amount scale and the tolerances read from a bank sheet.
'
' WHY THIS EXISTS
'   A comparison with an unusable scale or tolerance would classify every
'   figure wrongly; it is not run, and the reason is shown instead.
'
' INPUTS
'   ScaleValue, AbsToleranceValue, RelToleranceValue
'     The values of the three named cells, as Value2.
'
'   ScaleName, AbsToleranceName, RelToleranceName
'     Their workbook names, for the message.
'
' RETURNS
'   An empty string when the scale is a number greater than zero and both
'   tolerances are numbers of zero or more; otherwise what is wrong.
'
' BEHAVIOR
'   Checks the scale, then the absolute and the relative tolerance, and
'   reports the first problem.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsNumberValue
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Report the first unusable setting
        If Not IsNumberValue(ScaleValue) Then
            SettingsProblem = "the amount scale (" & ScaleName & ") is not a number"
        ElseIf VBA.CDbl(ScaleValue) <= 0# Then
            SettingsProblem = "the amount scale (" & ScaleName & ") must be greater than zero"
        ElseIf Not IsNumberValue(AbsToleranceValue) Then
            SettingsProblem = "the absolute tolerance (" & AbsToleranceName & ") is not a number"
        ElseIf VBA.CDbl(AbsToleranceValue) < 0# Then
            SettingsProblem = "the absolute tolerance (" & AbsToleranceName & ") must not be negative"
        ElseIf Not IsNumberValue(RelToleranceValue) Then
            SettingsProblem = "the relative tolerance (" & RelToleranceName & ") is not a number"
        ElseIf VBA.CDbl(RelToleranceValue) < 0# Then
            SettingsProblem = "the relative tolerance (" & RelToleranceName & ") must not be negative"
        End If

End Function

Public Function HeadersProblem( _
    ByVal Headers As Variant, _
    ByVal ExpectedText As String) As String
'
'------------------------------------------------------------------------------
'                         CHECK THE HEADERS OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Check that a header row holds the expected headers in order, ignoring
'   case, spaces and line breaks.
'
' WHY THIS EXISTS
'   A moved or inserted column is found before any figure is read from the
'   wrong column.
'
' INPUTS
'   Headers
'     The header cells, (1, 1 To n), as Value2.
'
'   ExpectedText
'     The headers separated by "|"; an empty entry accepts any header.
'
' RETURNS
'   An empty string when every header matches; otherwise the first that
'   does not.
'
' BEHAVIOR
'   Compares each expected header with its cell.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   HeaderKey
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
    Dim Expected                As Variant      'Expected headers
    Dim Column                  As Long         'Column, 0-based

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Stop at the first header that differs
        Expected = VBA.Split(ExpectedText, "|")
        For Column = 0 To UBound(Expected)
            If VBA.Len(Expected(Column)) > 0 Then
                If HeaderKey(Headers(1, Column + 1)) <> HeaderKey(Expected(Column)) Then
                    HeadersProblem = "column " & (Column + 1) & " of the table is headed '" & _
                        SafeStr(Headers(1, Column + 1)) & "', expected '" & Expected(Column) & "'"
                    Exit Function
                End If
            End If
        Next Column

End Function

Public Function SummaryText( _
    ByRef Counts() As Long, _
    ByVal ItemName As String, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double) As String
'
'------------------------------------------------------------------------------
'                          DESCRIBE A RECONCILIATION
'------------------------------------------------------------------------------
' PURPOSE
'   Describe a reconciliation in one line for its summary cell and the run
'   message.
'
' WHY THIS EXISTS
'   The sheet and the message say the same, built in one place.
'
' INPUTS
'   Counts
'     As filled by CompareNettingSets or CompareTransactions.
'
'   ItemName
'     "netting sets" or "transactions".
'
'   ScaleFactor, AbsTolerance, RelTolerance
'     As used.
'
' RETURNS
'   The counts of every class, the scale and the tolerances, separated by
'   " | ".
'
' BEHAVIOR
'   Joins the counts in a fixed order.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NumberText
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPOSE
'------------------------------------------------------------------------------
    'Join the counts, the scale and the tolerances
        SummaryText = "bank " & ItemName & " " & Counts(RCN_SETS) & _
            " | figures compared " & Counts(RCN_COMPARED) & ": MATCH " & Counts(RCN_MATCH) & _
            ", DIFFERENCE " & Counts(RCN_DIFF) & _
            " | not applicable " & Counts(RCN_NA) & _
            " | missing in calculator " & Counts(RCN_MISSING) & _
            " | not in bank file " & Counts(RCN_NOTINBANK) & _
            " | duplicate rows " & Counts(RCN_DUPLICATE) & _
            " | withheld " & Counts(RCN_WITHHELD) & _
            " | excluded " & Counts(RCN_EXCLUDED) & _
            " | invalid input " & Counts(RCN_INVALID) & _
            " | scale " & NumberText(ScaleFactor) & _
            " | tolerance " & NumberText(AbsTolerance) & " or " & NumberText(RelTolerance * 100#) & "%"

End Function


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub AddRow( _
    ByRef OutRows() As Variant, _
    ByRef OutCount As Long, _
    ByVal RowId As String, _
    ByVal BankRow As Variant, _
    ByVal Context As String, _
    ByVal Status As String, _
    ByVal Measure As String, _
    ByVal BankValue As Variant, _
    ByVal CalcValue As Variant, _
    ByVal ResultLabel As String, _
    ByVal Note As String, _
    Optional ByVal Difference As Variant, _
    Optional ByVal RelativeDifference As Variant)
'
'------------------------------------------------------------------------------
'                              APPEND ONE OUTPUT ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Append one output row. Blank fields are left Empty, so that the sheet
'   shows empty cells rather than zeros.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
    'Fill the next row, leaving every blank field Empty
        OutCount = OutCount + 1
        If VBA.Len(RowId) > 0 Then OutRows(OutCount, RC_ID) = RowId
        OutRows(OutCount, RC_BANKROW) = BankRow
        If VBA.Len(Context) > 0 Then OutRows(OutCount, RC_CONTEXT) = Context
        If VBA.Len(Status) > 0 Then OutRows(OutCount, RC_STATUS) = Status
        If VBA.Len(Measure) > 0 Then OutRows(OutCount, RC_MEASURE) = Measure
        OutRows(OutCount, RC_BANK) = BankValue
        OutRows(OutCount, RC_CALC) = CalcValue
        If Not IsMissing(Difference) Then OutRows(OutCount, RC_DIFF) = Difference
        If Not IsMissing(RelativeDifference) Then OutRows(OutCount, RC_REL) = RelativeDifference
        OutRows(OutCount, RC_RESULT) = ResultLabel
        If VBA.Len(Note) > 0 Then OutRows(OutCount, RC_NOTE) = Note

End Sub

Private Function BankFigure( _
    ByVal Figure As Variant, _
    ByVal IsCount As Boolean, _
    ByVal ScaleFactor As Double) As Double
'
'------------------------------------------------------------------------------
'                         CONVERT A BANK FIGURE TO UNITS
'------------------------------------------------------------------------------
' PURPOSE
'   A bank amount times the scale; a count as entered.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Scale an amount, not a count
        If IsCount Then
            BankFigure = VBA.CDbl(Figure)
        Else
            BankFigure = VBA.CDbl(Figure) * ScaleFactor
        End If

End Function

Private Function BankAmount( _
    ByVal Amount As Variant, _
    ByVal ScaleFactor As Double) As Variant
'
'------------------------------------------------------------------------------
'                          SCALE A BANK AMOUNT IF ANY
'------------------------------------------------------------------------------
' PURPOSE
'   A bank amount in units; Empty when the cell holds no number.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Scale a number; leave anything else Empty
        If IsNumberValue(Amount) Then
            BankAmount = VBA.CDbl(Amount) * ScaleFactor
        Else
            BankAmount = Empty
        End If

End Function

Private Function NumberOrEmpty( _
    ByVal Content As Variant) As Variant
'
'------------------------------------------------------------------------------
'                            A NUMBER, OR NOTHING
'------------------------------------------------------------------------------
' PURPOSE
'   The number a cell holds; Empty for anything else.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Keep a number; leave anything else Empty
        If IsNumberValue(Content) Then
            NumberOrEmpty = VBA.CDbl(Content)
        Else
            NumberOrEmpty = Empty
        End If

End Function

Private Function NumberOf( _
    ByVal Content As Variant) As Double
'
'------------------------------------------------------------------------------
'                              A NUMBER, OR ZERO
'------------------------------------------------------------------------------
' PURPOSE
'   The number a cell holds; 0 for anything else.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Keep a number; count anything else as 0
        If IsNumberValue(Content) Then
            NumberOf = VBA.CDbl(Content)
        End If

End Function

Private Function IsNumberValue( _
    ByVal Content As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER A VALUE IS A NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   True for a numeric value; False for text, even text that reads as a
'   number, a logical value, an error value and Empty.
'
' NOTES
'   A number stored as text is not read: its meaning depends on the
'   locale.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Accept the numeric types only
        Select Case VarType(Content)
            Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal, vbByte
                IsNumberValue = True
            Case Else
                IsNumberValue = False
        End Select

End Function

Private Function IsBlankBankCell( _
    ByVal Content As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER A BANK CELL IS BLANK
'------------------------------------------------------------------------------
' PURPOSE
'   True for an empty cell or one holding spaces only; an error value is
'   not blank.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'An error value is an entry: it is reported, not skipped
        If IsError(Content) Then
            IsBlankBankCell = False
        Else
            IsBlankBankCell = (VBA.Len(SafeStr(Content)) = 0)
        End If

End Function

Private Function BankRowHasData( _
    ByRef Bank As Variant, _
    ByVal BankRow As Long, _
    ByVal CommentColumn As Long) As Boolean
'
'------------------------------------------------------------------------------
'                        TELL WHETHER A BANK ROW HAS DATA
'------------------------------------------------------------------------------
' PURPOSE
'   True when a cell before the comment column is not blank.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Column                  As Long         'Bank column

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Stop at the first cell with a value
        For Column = 1 To CommentColumn - 1
            If Not IsBlankBankCell(Bank(BankRow, Column)) Then
                BankRowHasData = True
                Exit Function
            End If
        Next Column

End Function

Private Function DescribeValue( _
    ByVal Content As Variant) As String
'
'------------------------------------------------------------------------------
'                        DESCRIBE A VALUE THAT IS NOT A NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Name a value for an INVALID INPUT note.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DESCRIBE
'------------------------------------------------------------------------------
    'An error value, a logical value or text
        If IsError(Content) Then
            DescribeValue = "an error value"
        ElseIf VarType(Content) = vbBoolean Then
            DescribeValue = "the logical value " & VBA.UCase$(VBA.CStr(Content))
        Else
            DescribeValue = "the text '" & VBA.Left$(SafeStr(Content), 60) & "'"
        End If

End Function

Private Function HeaderKey( _
    ByVal Header As Variant) As String
'
'------------------------------------------------------------------------------
'                        REDUCE A HEADER TO ITS COMPARISON KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Lower case, without spaces or line breaks.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REDUCE
'------------------------------------------------------------------------------
    'Drop spaces and line breaks, then lower the case
        HeaderKey = VBA.LCase$(VBA.Replace(VBA.Replace(VBA.Replace(SafeStr(Header), " ", vbNullString), _
            vbCr, vbNullString), vbLf, vbNullString))

End Function

Private Function IsTotalRow( _
    ByRef Results As Variant, _
    ByVal RowIndex As Long) As Boolean
'
'------------------------------------------------------------------------------
'                        TELL WHETHER A RESULTS ROW IS A TOTAL
'------------------------------------------------------------------------------
' PURPOSE
'   True for a TOTAL row: its ID starts with TOTAL and it has no MNA flag,
'   which every netting-set row has.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'A TOTAL row carries no MNA flag
        IsTotalRow = (VBA.Left$(UTxt(Results(RowIndex, RS_COL_ID)), 6) = "TOTAL " And _
            VBA.Len(SafeStr(Results(RowIndex, RS_COL_MNA))) = 0)

End Function

Private Function NumberText( _
    ByVal Value As Double) As String
'
'------------------------------------------------------------------------------
'                     WRITE A NUMBER THE SAME IN EVERY LOCALE
'------------------------------------------------------------------------------
' PURPOSE
'   A number with a full stop as decimal separator, a leading zero and no
'   exponent for the scales and tolerances in use.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Str writes a full stop in every locale; add the zero it drops
        NumberText = VBA.Trim$(VBA.Str$(Value))
        If VBA.Left$(NumberText, 1) = "." Then
            NumberText = "0" & NumberText
        ElseIf VBA.Left$(NumberText, 2) = "-." Then
            NumberText = "-0" & VBA.Mid$(NumberText, 2)
        End If

End Function

Private Function RowCount( _
    ByRef Block As Variant) As Long
'
'------------------------------------------------------------------------------
'                           COUNT THE ROWS OF A BLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of a 2-D array; 0 for anything else, such as Empty.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Count the rows of an array only
        If IsArray(Block) Then
            RowCount = UBound(Block, 1) - LBound(Block, 1) + 1
        End If

End Function

Private Function TrimRows( _
    ByRef Source() As Variant, _
    ByVal Filled As Long, _
    ByVal ColumnCount As Long) As Variant
'
'------------------------------------------------------------------------------
'                         KEEP THE FILLED ROWS OF A BLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   Copy the first Filled rows of a block into a block of that size.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result()                As Variant      'The rows returned
    Dim RowIndex                As Long         'Row
    Dim Column                  As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy cell by cell into a block of the filled size
        ReDim Result(1 To Filled, 1 To ColumnCount)
        For RowIndex = 1 To Filled
            For Column = 1 To ColumnCount
                Result(RowIndex, Column) = Source(RowIndex, Column)
            Next Column
        Next RowIndex
        TrimRows = Result

End Function
