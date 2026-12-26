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
'   at the start of every operation. Load a bank's figures from a file
'   into a bank sheet (LoadBankFile), or empty a bank sheet
'   (ClearBankFigures).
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
'   CORE_Reconcile for the comparison; CORE_BankFile for reading a bank
'   file; CORE_Util for the tables and names; CORE_Config for the layout.
'
' NOTES
'   The ReconSummary sheet is formulas only: it reads the two reconciliation
'   sheets through their row-count names and follows their filters.
'
' PUBLIC SURFACE
'   None outside this VBA project. ReconcileAfterRun,
'   ClearReconciliations, LoadBankFile and ClearBankFigures are Public for
'   M_Main; Option Private Module keeps them off the macro list.
'
' STATE OWNERSHIP
'   None. Writes the two reconciliation sheets and their named cells; a
'   load writes one bank sheet, its load cell, and rows appended to
'   Checks.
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

    'Bank files: the largest file read, and the start of each result line
    Private Const MAX_FILE_BYTES    As Long = 52428800      'Larger files are refused (50 MB)
    Private Const LOAD_DONE         As String = "LOADED"    'Rows were loaded
    Private Const LOAD_REFUSED      As String = "REFUSED"   'Nothing was loaded
    Private Const LOAD_CANCELLED    As String = "CANCELLED" 'The user kept the figures on the sheet
    Private Const LOAD_CLEARED      As String = "CLEARED"   'The bank table was emptied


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
'                                  BANK FILES
'
'------------------------------------------------------------------------------
'

Public Function LoadBankFile( _
    ByVal SheetName As String, _
    ByVal FilePath As String, _
    ByVal Confirm As Boolean) As String
'
'------------------------------------------------------------------------------
'                        LOAD A BANK FILE INTO A BANK SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Read a bank's figures from a delimited text file or a workbook and
'   load them into BankNettingSets or BankTransactions.
'
' WHY THIS EXISTS
'   Figures pasted by hand carry the faults of a paste; the file is
'   checked against the contract of the sheet before anything is written
'   (docs/methodology/BANK_FILES.md, #366).
'
' INPUTS
'   SheetName
'     SH_BANKNS or SH_BANKTX.
'
'   FilePath
'     The file: .csv or .txt (delimited text), or .xlsx, .xlsm or .xls
'     (its first sheet).
'
'   Confirm
'     True to ask before the figures already on the sheet are replaced;
'     False replaces them without asking (automation and tests).
'
' RETURNS
'   A result line: "LOADED | n read | n loaded | n rejected | <message>",
'   "REFUSED | <message>" or "CANCELLED | <message>".
'
' BEHAVIOR
'   In order: check the sheet's layout, read the file, check it against
'   the contract (CORE_BankFile.CheckBankRecords) and that its rows fit
'   below the header; a refusal ends here and changes nothing. Then,
'   unless the user keeps the figures on the sheet, empty the bank table,
'   format its text columns as text, write the rows loaded, write the load
'   cell, empty the reconciliation of the sheet (its figures have
'   changed) and append one INFO row and one WARNING row per rejected row
'   to Checks.
'
' ERROR POLICY
'   A file that cannot be read, a damaged layout and a file that breaks
'   the contract give a REFUSED line, not an error; unexpected errors are
'   raised to M_Main.
'
' DEPENDENCIES
'   CORE_BankFile: DecodeText, SplitRecords, CheckBankRecords,
'   BankTextColumns;
'   CORE_Reconcile: HeadersProblem, HasBankRows; ReadTextCells,
'   ReadWorkbookCells, AppendLoadChecks, ClearKind; CORE_Util: NamedCell,
'   TableRange, LastDataRowAny
'
' NOTES
'   Only the file's name, never its folder, is written to the workbook.
'   The amount scale and the tolerances of the sheet are not changed.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Reconcile.LoadBankFile"

    Dim Kind                    As Long         'BF_NETTING or BF_TRANSACTION
    Dim HeaderName              As String       'Workbook name of the bank header cell
    Dim InfoName                As String       'Workbook name of the load cell
    Dim Headers                 As String       'Headers the sheet must hold
    Dim ColumnCount             As Long         'Columns of the bank table
    Dim CommentColumn           As Long         'Its comment column
    Dim FileName                As String       'The file's name, without its folder
    Dim Extension               As String       'Its extension, in lower case
    Dim Header                  As Range        'Bank header cell
    Dim Sheet                   As Worksheet    'Bank sheet
    Dim FirstRow                As Long         'First data row
    Dim LastRow                 As Long         'Last data row before the load
    Dim Records                 As Variant      'Records of the file
    Dim Lines()                 As Long         'Their lines
    Dim Problem                 As String       'Why nothing is loaded
    Dim Loaded                  As Variant      'Rows to write
    Dim LoadedCount             As Long         'Their number
    Dim Rejected                As Variant      'Rows rejected
    Dim RejectedCount           As Long         'Their number
    Dim Existing                As Variant      'Rows on the sheet before the load
    Dim Summary                 As String       'What the load did
    Dim TextColumns             As String       'Text columns of the sheet, as |n|
    Dim Column                  As Long         'Column formatted

'------------------------------------------------------------------------------
' SET UP THE SHEET
'------------------------------------------------------------------------------
    'The sheet, its names and its columns
        FileName = VBA.Mid$(FilePath, VBA.InStrRev(VBA.Replace(FilePath, "/", "\"), "\", -1, vbBinaryCompare) + 1)
        If SheetName = SH_BANKNS Then
            Kind = BF_NETTING
            HeaderName = NM_BN_HEADER
            InfoName = NM_BN_LOADINFO
            Headers = BN_HEADERS
            ColumnCount = BN_NCOLS
            CommentColumn = BN_COMMENT
        ElseIf SheetName = SH_BANKTX Then
            Kind = BF_TRANSACTION
            HeaderName = NM_BT_HEADER
            InfoName = NM_BT_LOADINFO
            Headers = BT_HEADERS
            ColumnCount = BT_NCOLS
            CommentColumn = BT_COMMENT
        Else
            LoadBankFile = LOAD_REFUSED & " | " & SheetName & " is not a bank sheet."
            Exit Function
        End If
    'The table must be where its name says, with the columns in their order
        Set Header = NamedCell(HeaderName)
        If Header Is Nothing Then
            Problem = "the workbook name " & HeaderName & " is missing"
        ElseIf Header.Worksheet.Name <> SheetName Or Header.Column <> COL_OFFSET + 1 Then
            Problem = "the workbook name " & HeaderName & " is not in column C of " & SheetName
        Else
            Set Sheet = Header.Worksheet
            Problem = CORE_Reconcile.HeadersProblem(TableRange(Sheet, Header.Row, 1, Header.Row, ColumnCount).Value2, _
                Headers)
        End If
        If VBA.Len(Problem) > 0 Then
            LoadBankFile = LOAD_REFUSED & " | " & FileName & ": nothing was loaded, because " & Problem & "."
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ AND CHECK THE FILE
'------------------------------------------------------------------------------
    'Read it by its kind
        Extension = VBA.LCase$(VBA.Mid$(FileName, VBA.InStrRev(FileName, ".", -1, vbBinaryCompare) + 1))
        Select Case Extension
            Case "csv", "txt"
                Problem = ReadTextCells(FilePath, Records, Lines)
            Case "xlsx", "xlsm", "xls"
                Problem = ReadWorkbookCells(FilePath, Records, Lines)
            Case Else
                Problem = "it is not a .csv, .txt, .xlsx, .xlsm or .xls file"
        End Select
    'Check it against the contract of the sheet
        If VBA.Len(Problem) = 0 Then
            Problem = CORE_BankFile.CheckBankRecords(Kind, Records, Lines, Loaded, LoadedCount, Rejected, _
                RejectedCount)
        End If
        If VBA.Len(Problem) > 0 Then
            If VBA.Right$(Problem, 1) <> "." Then
                Problem = Problem & "."
            End If
            LoadBankFile = LOAD_REFUSED & " | " & FileName & ": nothing was loaded, because " & Problem & _
                " " & SheetName & " is unchanged."
            Exit Function
        End If
    'Refuse rows that would not fit below the header, before anything is changed
        If LoadedCount > Sheet.Rows.Count - Header.Row Then
            LoadBankFile = LOAD_REFUSED & " | " & FileName & ": nothing was loaded, because its " & LoadedCount & _
                " rows do not fit below the header of " & SheetName & ". " & SheetName & " is unchanged."
            Exit Function
        End If

'------------------------------------------------------------------------------
' REPLACE THE FIGURES ON THE SHEET
'------------------------------------------------------------------------------
    'Figures already on the sheet are replaced only when the user agrees
        FirstRow = Header.Row + 1
        LastRow = LastDataRowAny(Sheet, FirstRow, ColumnCount, 0)
        If LastRow >= FirstRow Then
            Existing = TableRange(Sheet, FirstRow, 1, LastRow, ColumnCount).Value2
        End If
        If Confirm And CORE_Reconcile.HasBankRows(Existing, CommentColumn) Then
            If VBA.MsgBox(SheetName & " already holds figures." & vbLf & vbLf & "Replace them with the " & _
                    LoadedCount & " row(s) of " & FileName & "?", vbYesNo + vbExclamation + vbDefaultButton2, _
                    "K-SFTs") <> vbYes Then
                LoadBankFile = LOAD_CANCELLED & " | " & SheetName & " is unchanged."
                Exit Function
            End If
        End If
    'Show the rows a filter hides, empty the table, format the text columns of
    'the rows to write as text (beyond the rows the template formats too, so
    'that an ID such as 00123 stays text), then write the rows in one call
        ShowAllRows Sheet
        If LastRow >= FirstRow Then
            TableRange(Sheet, FirstRow, 1, LastRow, ColumnCount).ClearContents
        End If
        If LoadedCount > 0 Then
            TextColumns = CORE_BankFile.BankTextColumns(Kind)
            For Column = 1 To ColumnCount
                If VBA.InStr(1, TextColumns, "|" & Column & "|", vbBinaryCompare) > 0 Then
                    TableRange(Sheet, FirstRow, Column, FirstRow + LoadedCount - 1, Column).NumberFormat = "@"
                End If
            Next Column
            TableRange(Sheet, FirstRow, 1, FirstRow + LoadedCount - 1, ColumnCount).Value = Loaded
        End If

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'The load cell of the sheet, the reconciliation it makes stale, and Checks
        Summary = "Loaded " & Stamp() & " from " & FileName & ": " & (LoadedCount + RejectedCount) & _
            " row(s) read, " & LoadedCount & " loaded, " & RejectedCount & " rejected" & _
            IIf(RejectedCount > 0, " (see Checks).", ".")
        If Not NamedCell(InfoName) Is Nothing Then
            NamedCell(InfoName).Value = Summary
        End If
        ClearKind IIf(Kind = BF_NETTING, KIND_NS, KIND_TX), "No reconciliation: bank figures loaded " & Stamp() & _
            " into " & SheetName & "; press Run SFT to compare them."
        AppendLoadChecks SheetName, FileName, Summary, Rejected, RejectedCount
        LoadBankFile = LOAD_DONE & " | " & (LoadedCount + RejectedCount) & " read | " & LoadedCount & _
            " loaded | " & RejectedCount & " rejected | " & Summary & " The amount scale and the tolerances of " & _
            SheetName & " are unchanged; press Run SFT to compare."

End Function

Public Function ClearBankFigures( _
    ByVal SheetName As String, _
    ByVal Confirm As Boolean) As String
'
'------------------------------------------------------------------------------
'                         EMPTY THE TABLE OF A BANK SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the bank table of BankNettingSets or BankTransactions, with its
'   load cell and the reconciliation that compared its figures.
'
' WHY THIS EXISTS
'   A bank sheet is emptied before figures of another date or bank are
'   entered; selecting and deleting 5,000 rows by hand misses rows below
'   a filter (#366).
'
' INPUTS
'   SheetName
'     SH_BANKNS or SH_BANKTX.
'
'   Confirm
'     True to ask before figures are deleted; False deletes them without
'     asking (automation and tests).
'
' RETURNS
'   A result line: "CLEARED | <message>", "REFUSED | <message>" or
'   "CANCELLED | <message>".
'
' BEHAVIOR
'   Checks the sheet's layout, asks when the table holds figures, then
'   empties the table and the load cell and empties the reconciliation of
'   the sheet. The amount scale and the tolerances stay.
'
' ERROR POLICY
'   A damaged layout gives a REFUSED line, not an error; unexpected errors
'   are raised to M_Main.
'
' DEPENDENCIES
'   CORE_Reconcile.HeadersProblem; ClearKind; CORE_Util: NamedCell,
'   TableRange, LastDataRowAny
'
' NOTES
'   Checks is not changed: it holds the findings of the last operation.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Reconcile.ClearBankFigures"

    Dim HeaderName              As String       'Workbook name of the bank header cell
    Dim InfoName                As String       'Workbook name of the load cell
    Dim Headers                 As String       'Headers the sheet must hold
    Dim ColumnCount             As Long         'Columns of the bank table
    Dim Kind                    As Long         'KIND_NS or KIND_TX
    Dim Header                  As Range        'Bank header cell
    Dim Sheet                   As Worksheet    'Bank sheet
    Dim Problem                 As String       'Why nothing is cleared
    Dim FirstRow                As Long         'First data row
    Dim LastRow                 As Long         'Last data row

'------------------------------------------------------------------------------
' SET UP THE SHEET
'------------------------------------------------------------------------------
    'The sheet, its names and its columns
        If SheetName = SH_BANKNS Then
            HeaderName = NM_BN_HEADER
            InfoName = NM_BN_LOADINFO
            Headers = BN_HEADERS
            ColumnCount = BN_NCOLS
            Kind = KIND_NS
        ElseIf SheetName = SH_BANKTX Then
            HeaderName = NM_BT_HEADER
            InfoName = NM_BT_LOADINFO
            Headers = BT_HEADERS
            ColumnCount = BT_NCOLS
            Kind = KIND_TX
        Else
            ClearBankFigures = LOAD_REFUSED & " | " & SheetName & " is not a bank sheet."
            Exit Function
        End If
    'The table must be where its name says, with the columns in their order
        Set Header = NamedCell(HeaderName)
        If Header Is Nothing Then
            Problem = "the workbook name " & HeaderName & " is missing"
        ElseIf Header.Worksheet.Name <> SheetName Or Header.Column <> COL_OFFSET + 1 Then
            Problem = "the workbook name " & HeaderName & " is not in column C of " & SheetName
        Else
            Set Sheet = Header.Worksheet
            Problem = CORE_Reconcile.HeadersProblem(TableRange(Sheet, Header.Row, 1, Header.Row, ColumnCount).Value2, _
                Headers)
        End If
        If VBA.Len(Problem) > 0 Then
            ClearBankFigures = LOAD_REFUSED & " | Nothing was cleared, because " & Problem & "."
            Exit Function
        End If

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Ask before figures are deleted
        FirstRow = Header.Row + 1
        LastRow = LastDataRowAny(Sheet, FirstRow, ColumnCount, 0)
        If Confirm And LastRow >= FirstRow Then
            If VBA.MsgBox("Delete the " & (LastRow - FirstRow + 1) & " row(s) of bank figures on " & SheetName & _
                    "?" & vbLf & vbLf & "The amount scale and the tolerances stay.", _
                    vbYesNo + vbExclamation + vbDefaultButton2, "K-SFTs") <> vbYes Then
                ClearBankFigures = LOAD_CANCELLED & " | " & SheetName & " is unchanged."
                Exit Function
            End If
        End If
    'Show the rows a filter hides, then empty the table and the load cell
        ShowAllRows Sheet
        If LastRow >= FirstRow Then
            TableRange(Sheet, FirstRow, 1, LastRow, ColumnCount).ClearContents
        End If
        If Not NamedCell(InfoName) Is Nothing Then
            NamedCell(InfoName).ClearContents
        End If
    'The reconciliation of the sheet compared figures that are gone
        ClearKind Kind, "No reconciliation: the bank figures on " & SheetName & " were cleared " & Stamp() & "."

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Say what was done
        If LastRow >= FirstRow Then
            ClearBankFigures = LOAD_CLEARED & " | " & (LastRow - FirstRow + 1) & " row(s) of bank figures deleted " & _
                "from " & SheetName & ". The amount scale and the tolerances stay."
        Else
            ClearBankFigures = LOAD_CLEARED & " | " & SheetName & " held no bank figures."
        End If

End Function

Private Function ReadTextCells( _
    ByVal FilePath As String, _
    ByRef Records As Variant, _
    ByRef Lines() As Long) As String
'
'------------------------------------------------------------------------------
'                     READ THE RECORDS OF A DELIMITED TEXT FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Read the bytes of a text file, decode them and split them into
'   records; return why the file cannot be read, or "".
'
' WHY THIS EXISTS
'   The file is read as bytes, never through Excel's own text import,
'   which converts numbers and dates by the Windows locale.
'
' INPUTS
'   FilePath
'     The file.
'
'   Records, Lines
'     Receive the records and their lines (CORE_BankFile.SplitRecords).
'
' RETURNS
'   "" when the file was read; otherwise the reason.
'
' BEHAVIOR
'   A file that does not exist, cannot be opened or is larger than
'   MAX_FILE_BYTES is not read.
'
' ERROR POLICY
'   A file error becomes the returned reason; the file is closed.
'
' DEPENDENCIES
'   CORE_BankFile: DecodeText, SplitRecords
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
    Const PROC_NAME             As String = "M_Reconcile.ReadTextCells"

    Dim FileNumber              As Integer      'Open file; 0 when none
    Dim ByteCount               As Long         'Size of the file
    Dim Bytes()                 As Byte         'Its bytes
    Dim Encoding                As String       'Encoding found
    Dim Delimiter               As String       'Delimiter found

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn a file error into the reason
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ THE BYTES
'------------------------------------------------------------------------------
    'The file must exist and fit
        If VBA.Len(VBA.Dir$(FilePath)) = 0 Then
            ReadTextCells = "the file does not exist"
            Exit Function
        End If
        FileNumber = VBA.FreeFile
        Open FilePath For Binary Access Read As #FileNumber
        ByteCount = VBA.LOF(FileNumber)
        If ByteCount > MAX_FILE_BYTES Then
            Close #FileNumber
            ReadTextCells = "the file is larger than 50 MB"
            Exit Function
        End If
        If ByteCount > 0 Then
            ReDim Bytes(0 To ByteCount - 1)
            Get #FileNumber, , Bytes
        End If
        Close #FileNumber
        FileNumber = 0

'------------------------------------------------------------------------------
' DECODE AND SPLIT
'------------------------------------------------------------------------------
    'Decode the bytes and split the text into records
        If ByteCount > 0 Then
            Records = CORE_BankFile.SplitRecords(CORE_BankFile.DecodeText(Bytes, ByteCount, Encoding), Delimiter, _
                Lines)
        Else
            Records = Empty
        End If
        ReadTextCells = vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

ErrorHandler:
    'Close the file and give the reason
        ReadTextCells = "the file cannot be read (" & Err.Description & ")"
        On Error Resume Next
        If FileNumber <> 0 Then
            Close #FileNumber
        End If
        On Error GoTo 0

End Function

Private Function ReadWorkbookCells( _
    ByVal FilePath As String, _
    ByRef Records As Variant, _
    ByRef Lines() As Long) As String
'
'------------------------------------------------------------------------------
'                    READ THE CELLS OF A WORKBOOK'S FIRST SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Open a workbook read-only with its macros disabled, read the used
'   range of its first sheet and close it; return why it cannot be read,
'   or "".
'
' WHY THIS EXISTS
'   A bank's figures often come as a workbook. Its macros must never run,
'   and it must not stay open.
'
' INPUTS
'   FilePath
'     The workbook.
'
'   Records, Lines
'     Receive the cells, (1 To rows, 1 To columns), as Value2, and the
'     sheet row of each.
'
' RETURNS
'   "" when the workbook was read; otherwise the reason.
'
' BEHAVIOR
'   Refuses a workbook of that name that is already open, which Excel
'   would hand back instead of opening it, and which must not be closed.
'   Otherwise opens it with AutomationSecurity set to force-disable, without
'   updating links, read-only and without adding it to the recent files;
'   reads the first worksheet's used range; closes it without saving; puts
'   the security setting back.
'
' ERROR POLICY
'   An error becomes the returned reason; the workbook is closed and the
'   setting restored.
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   Run in Excel only: the LibreOffice harness tests text files.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Reconcile.ReadWorkbookCells"
    Const FORCE_DISABLE         As Long = 3     'msoAutomationSecurityForceDisable

    Dim SavedSecurity           As Long         'AutomationSecurity before the call
    Dim Book                    As Workbook     'The workbook read
    Dim Used                    As Range        'Used range of its first sheet
    Dim Values                  As Variant      'Its values
    Dim RowIndex                As Long         'Row numbered
    Dim OpenBook                As Workbook     'A workbook open in Excel
    Dim BookName                As String       'The file's name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn an error into the reason; keep the security setting to restore it
        On Error GoTo ErrorHandler
        BookName = VBA.Dir$(FilePath)
        If VBA.Len(BookName) = 0 Then
            ReadWorkbookCells = "the file does not exist"
            Exit Function
        End If
    'Refuse a workbook that is open, so that the user's copy is never closed
        For Each OpenBook In Application.Workbooks
            If VBA.StrComp(OpenBook.Name, BookName, vbTextCompare) = 0 Then
                ReadWorkbookCells = "a workbook named " & BookName & " is open in Excel: close it, then load " & _
                    "the file again"
                Exit Function
            End If
        Next OpenBook
        SavedSecurity = Application.AutomationSecurity

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Open it with its macros disabled, read the first sheet, close it
        Application.AutomationSecurity = FORCE_DISABLE
        Set Book = Application.Workbooks.Open(FileName:=FilePath, UpdateLinks:=0, ReadOnly:=True, _
            AddToMru:=False)
        Set Used = Book.Worksheets(1).UsedRange
        If Used.Cells.Count = 1 Then
            ReDim Values(1 To 1, 1 To 1)
            Values(1, 1) = Used.Value2
        Else
            Values = Used.Value2
        End If
        ReDim Lines(1 To UBound(Values, 1))
        For RowIndex = 1 To UBound(Values, 1)
            Lines(RowIndex) = Used.Row + RowIndex - 1
        Next RowIndex
        Set Used = Nothing
        Book.Close SaveChanges:=False
        Set Book = Nothing
        Application.AutomationSecurity = SavedSecurity
        Records = Values
        ReadWorkbookCells = vbNullString

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

ErrorHandler:
    'Give the reason, close the workbook and restore the setting
        ReadWorkbookCells = "the workbook cannot be read (" & Err.Description & ")"
        On Error Resume Next
        Set Used = Nothing
        If Not Book Is Nothing Then
            Book.Close SaveChanges:=False
        End If
        Set Book = Nothing
        If SavedSecurity <> 0 Then
            Application.AutomationSecurity = SavedSecurity
        End If
        On Error GoTo 0

End Function

Private Sub AppendLoadChecks( _
    ByVal SheetName As String, _
    ByVal FileName As String, _
    ByVal Summary As String, _
    ByRef Rejected As Variant, _
    ByVal RejectedCount As Long)
'
'------------------------------------------------------------------------------
'                        REPORT A LOAD ON THE CHECKS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Append to Checks one INFO row for the load and one WARNING row for
'   each row of the file that was not loaded, with its line and reason.
'
' WHY THIS EXISTS
'   Each rejection must stay readable after the message is closed; the
'   next run clears Checks, as it does for every operation.
'
' INPUTS
'   SheetName, FileName
'     The bank sheet and the file's name.
'
'   Summary
'     What the load did, for the INFO row.
'
'   Rejected, RejectedCount
'     The rows rejected (CORE_BankFile.CheckBankRecords).
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes below the last row of the Checks table: Severity, Sheet,
'   Row (blank: a line of the file is not a row of the workbook),
'   Reference (the file, its line and the column at fault) and Message.
'
' ERROR POLICY
'   A Checks table that cannot be located is skipped: the load cell and
'   the message still report the load.
'
' DEPENDENCIES
'   CORE_Util: TableFirstRow, GetSheet, LastDataRowAny, TableRange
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
    Dim FirstRow                As Long         'First data row of Checks
    Dim NextRow                 As Long         'First free row
    Dim Sheet                   As Worksheet    'Checks
    Dim Block()                 As Variant      'Rows to append
    Dim RowIndex                As Long         'Rejected row
    Dim Reference               As String       'Its reference

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Locate the first free row below the table
        FirstRow = TableFirstRow(SH_CHECKS)
        If FirstRow = 0 Then
            Exit Sub
        End If
        Set Sheet = GetSheet(SH_CHECKS)
        NextRow = LastDataRowAny(Sheet, FirstRow, CK_NCOLS, 0) + 1
        If NextRow < FirstRow Then
            NextRow = FirstRow
        End If
    'One INFO row, then one WARNING row per rejected row
        ReDim Block(1 To RejectedCount + 1, 1 To CK_NCOLS)
        Block(1, 1) = SEV_INFO
        Block(1, 2) = SheetName
        Block(1, 4) = FileName
        Block(1, 5) = Summary
        For RowIndex = 1 To RejectedCount
            Reference = FileName & ", line " & Rejected(RowIndex, BR_LINE)
            If VBA.Len(SafeStr(Rejected(RowIndex, BR_COLUMN))) > 0 Then
                Reference = Reference & ", " & Rejected(RowIndex, BR_COLUMN)
            End If
            Block(RowIndex + 1, 1) = SEV_WARN
            Block(RowIndex + 1, 2) = SheetName
            Block(RowIndex + 1, 4) = Reference
            Block(RowIndex + 1, 5) = "Row not loaded: " & Rejected(RowIndex, BR_REASON)
        Next RowIndex
        TableRange(Sheet, NextRow, 1, NextRow + RejectedCount, CK_NCOLS).Value = Block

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
'   2026-12-26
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
    'Format the columns first, so that an ID such as 00123 stays text (#413),
    'then write the rows in one call
        SheetName = IIf(Kind = KIND_NS, SH_RECON, SH_TXRECON)
        Set Sheet = GetSheet(SheetName)
        TopRow = OutputFirstRow(SheetName)
        FormatColumns Sheet, TopRow, RowsToWrite, RC_FORMATS
        TableRange(Sheet, TopRow, 1, TopRow + RowsToWrite - 1, RC_NCOLS).Value = Compared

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
