Attribute VB_Name = "CORE_BankFile"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_BankFile
'------------------------------------------------------------------------------
' PURPOSE
'   Read a bank's figures from a file for the bank sheets of the
'   reconciliation: decode the bytes of a delimited text file, split it
'   into records, and check the records (or the cells of a workbook's
'   first sheet) against the column contract of BankNettingSets or
'   BankTransactions, returning the rows to load and the rows rejected.
'
' WHY THIS EXISTS
'   A pasted file carries the usual faults: a column in another order, a
'   decimal comma read as text, a formula, a header that is not the one
'   expected. One documented contract, checked before anything is
'   written, turns each of them into a refusal of the whole file or the
'   rejection of one row with its line and reason
'   (docs/methodology/BANK_FILES.md).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   DecodeText: UTF-8 (with or without a byte order mark) when the bytes
'   are valid UTF-8, otherwise the Windows code page 1252.
'   SplitRecords: the delimiter is the semicolon, the comma or the tab,
'   whichever the header line holds outside quotes (in that order of
'   preference); fields may be quoted, with "" for a quote; CRLF, LF and
'   CR end a record.
'   CheckBankRecords: the first record that is not blank is the header.
'   Each header must name a column of the bank sheet, by its header on
'   the sheet or by its alias, ignoring case, spaces and punctuation; the
'   ID column is required, a column may not appear twice, and an unknown
'   header refuses the whole file. A record is rejected, with its line,
'   when it has no ID, a figure that is not a number, a text that starts
'   with "=" or a value beyond the header. A number has an optional sign,
'   digits and at most one decimal separator, a point or a comma; no
'   thousands separator and no exponent.
'
' ERROR POLICY
'   A file that breaks the contract is a result (a refusal or rejected
'   rows), not a VBA error. Unexpected errors are raised to the caller.
'
' DEPENDENCIES
'   CORE_Config for the bank sheet layouts and their file aliases;
'   CORE_Util for text conversion (SafeStr).
'
' NOTES
'   Numbers are converted with Val after a decimal comma is turned into a
'   point, so the result does not depend on the Windows locale.
'
' PUBLIC SURFACE
'   None outside this VBA project. DecodeText, SplitRecords,
'   CheckBankRecords and BankTextColumns, with the BF_ kind constants, are
'   Public for
'   M_Reconcile and the tests; Option Private Module keeps them off the
'   supported external surface.
'
' STATE OWNERSHIP
'   None. Every procedure works on its arguments only and touches no
'   workbook or file: M_Reconcile reads the file and writes the sheet.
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
    'What a file is loaded into
    Public Const BF_NETTING     As Long = 1     'BankNettingSets
    Public Const BF_TRANSACTION As Long = 2     'BankTransactions

    'Columns of the rejected rows CheckBankRecords returns
    Public Const BR_LINE        As Long = 1     'Line of the file, or row of the sheet read
    Public Const BR_COLUMN      As Long = 2     'Header of the column at fault; blank for the row
    Public Const BR_REASON      As Long = 3     'Why the row is rejected
    Public Const BR_NCOLS       As Long = 3     'Number of columns


'
'------------------------------------------------------------------------------
'
'                                  DECODING
'
'------------------------------------------------------------------------------
'
Public Function DecodeText( _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByRef Encoding As String) As String
'
'------------------------------------------------------------------------------
'                          DECODE THE BYTES OF A FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Turn the bytes of a text file into a string.
'
' WHY THIS EXISTS
'   A bank file comes in UTF-8 or in the Windows code page; reading it
'   as one when it is the other garbles every accented name.
'
' INPUTS
'   Bytes
'     The bytes, from index 0.
'
'   ByteCount
'     How many of them to read.
'
'   Encoding
'     Receives "UTF-8" or "Windows-1252".
'
' RETURNS
'   The text, without a byte order mark.
'
' BEHAVIOR
'   A UTF-8 byte order mark, or bytes that are all valid UTF-8, are read
'   as UTF-8; anything else as Windows-1252, whose bytes 128 to 159 are
'   mapped to their Unicode characters.
'
' ERROR POLICY
'   None: every byte sequence decodes.
'
' DEPENDENCIES
'   IsUtf8, Cp1252Char
'
' NOTES
'   UTF-8 characters beyond U+FFFF are replaced by U+FFFD.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position                As Long         'Next byte
    Dim Lead                    As Long         'First byte of a character
    Dim Code                    As Long         'Code point
    Dim Width                   As Long         'Bytes of the character
    Dim Index                   As Long         'Continuation byte
    Dim Parts()                 As String       'Characters decoded
    Dim PartCount               As Long         'Characters in Parts

'------------------------------------------------------------------------------
' CHOOSE THE ENCODING
'------------------------------------------------------------------------------
    'Nothing to decode in an empty file
        If ByteCount <= 0 Then
            Encoding = "UTF-8"
            DecodeText = vbNullString
            Exit Function
        End If
    'Skip a UTF-8 byte order mark
        If ByteCount >= 3 Then
            If Bytes(0) = &HEF And Bytes(1) = &HBB And Bytes(2) = &HBF Then
                Position = 3
            End If
        End If
        ReDim Parts(1 To ByteCount)

'------------------------------------------------------------------------------
' DECODE
'------------------------------------------------------------------------------
    'UTF-8 when it is valid UTF-8, character by character
        If IsUtf8(Bytes, Position, ByteCount) Then
            Encoding = "UTF-8"
            Do While Position < ByteCount
                Lead = Bytes(Position)
                If Lead < &H80 Then
                    Width = 1
                    Code = Lead
                ElseIf Lead < &HE0 Then
                    Width = 2
                    Code = Lead And &H1F
                ElseIf Lead < &HF0 Then
                    Width = 3
                    Code = Lead And &HF
                Else
                    Width = 4
                    Code = Lead And &H7
                End If
                For Index = 1 To Width - 1
                    Code = Code * 64 + (Bytes(Position + Index) And &H3F)
                Next Index
                If Code > &HFFFF& Then
                    Code = &HFFFD&
                End If
                PartCount = PartCount + 1
                Parts(PartCount) = VBA.ChrW$(Code)
                Position = Position + Width
            Loop
    'Otherwise the Windows code page, byte by byte
        Else
            Encoding = "Windows-1252"
            Do While Position < ByteCount
                PartCount = PartCount + 1
                Parts(PartCount) = Cp1252Char(Bytes(Position))
                Position = Position + 1
            Loop
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the characters
        If PartCount = 0 Then
            DecodeText = vbNullString
        Else
            ReDim Preserve Parts(1 To PartCount)
            DecodeText = VBA.Join(Parts, vbNullString)
        End If

End Function

Private Function IsUtf8( _
    ByRef Bytes() As Byte, _
    ByVal Start As Long, _
    ByVal ByteCount As Long) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER BYTES ARE UTF-8
'------------------------------------------------------------------------------
' PURPOSE
'   True when every byte from Start belongs to a well-formed UTF-8
'   character (no overlong two-byte form).
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position                As Long         'Next byte
    Dim Lead                    As Long         'First byte of a character
    Dim Width                   As Long         'Bytes of the character
    Dim Index                   As Long         'Continuation byte

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Walk the characters; any malformed one ends the test
        Position = Start
        Do While Position < ByteCount
            Lead = Bytes(Position)
            If Lead < &H80 Then
                Width = 1
            ElseIf Lead >= &HC2 And Lead < &HE0 Then
                Width = 2
            ElseIf Lead >= &HE0 And Lead < &HF0 Then
                Width = 3
            ElseIf Lead >= &HF0 And Lead < &HF5 Then
                Width = 4
            Else
                Exit Function
            End If
            If Position + Width > ByteCount Then
                Exit Function
            End If
            For Index = 1 To Width - 1
                If (Bytes(Position + Index) And &HC0) <> &H80 Then
                    Exit Function
                End If
            Next Index
            Position = Position + Width
        Loop
        IsUtf8 = True

End Function

Private Function Cp1252Char( _
    ByVal Value As Long) As String
'
'------------------------------------------------------------------------------
'                   DECODE ONE BYTE OF THE WINDOWS CODE PAGE
'------------------------------------------------------------------------------
' PURPOSE
'   The character of a Windows-1252 byte; bytes 128 to 159 have their
'   own characters, the five undefined ones become U+FFFD.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const HIGH_CODES As String = "20AC FFFD 201A 0192 201E 2026 2020 2021 02C6 2030 0160 2039 0152 FFFD 017D " & _
        "FFFD FFFD 2018 2019 201C 201D 2022 2013 2014 02DC 2122 0161 203A 0153 FFFD 017E 0178"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Bytes 128 to 159 from the table, the others are their own code point
        If Value >= 128 And Value <= 159 Then
            Cp1252Char = VBA.ChrW$(VBA.CLng("&H" & VBA.Mid$(HIGH_CODES, (Value - 128) * 5 + 1, 4)))
        Else
            Cp1252Char = VBA.ChrW$(Value)
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                                  RECORDS
'
'------------------------------------------------------------------------------
'
Public Function SplitRecords( _
    ByVal Text As String, _
    ByRef Delimiter As String, _
    ByRef Lines() As Long) As Variant
'
'------------------------------------------------------------------------------
'                      SPLIT DELIMITED TEXT INTO RECORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Split the text of a delimited file into records and fields.
'
' WHY THIS EXISTS
'   A field may be quoted and hold the delimiter, a quote or a line
'   break, so the text cannot be split on line breaks and delimiters
'   alone.
'
' INPUTS
'   Text
'     The decoded text.
'
'   Delimiter
'     Receives the delimiter found: ";", "," or vbTab; "," when the
'     header line holds none.
'
'   Lines
'     Receives the line of the file each record starts on, (1 To
'     records).
'
' RETURNS
'   The fields as strings, (1 To records, 1 To the most fields of a
'   record); a shorter record is padded with empty strings. Empty when the
'   text holds no record.
'
' BEHAVIOR
'   The delimiter is chosen on the first line, outside quotes: the
'   semicolon if it holds one, else the comma, else the tab. Quotes open
'   a field only at its start; inside one, "" is a quote. A line break
'   ends a record outside quotes. A last empty line is not a record.
'
' ERROR POLICY
'   None: an unclosed quote runs to the end of the text.
'
' DEPENDENCIES
'   ChooseDelimiter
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
    Dim Fields()                As String       'Fields of every record, record-major
    Dim FieldCounts()           As Long         'Fields of each record
    Dim RecordCount             As Long         'Records found
    Dim FieldTotal              As Long         'Fields found
    Dim MostFields              As Long         'Most fields of a record
    Dim Current                 As String       'Field being read
    Dim Position                As Long         'Next character
    Dim Character               As String       'Character read
    Dim InQuotes                As Boolean      'True inside a quoted field
    Dim AtFieldStart            As Boolean      'True before the first character of a field
    Dim Line                    As Long         'Line of the next character
    Dim RecordStart             As Long         'Line of the record being read
    Dim RecordFields            As Long         'Fields of the record being read
    Dim Result()                As Variant      'Records, as returned
    Dim Record                  As Long         'Record copied
    Dim Field                   As Long         'Field copied
    Dim Offset                  As Long         'First field of the record copied
    Dim TextLength              As Long         'Characters of the text

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Choose the delimiter on the header line
        Delimiter = ChooseDelimiter(Text)
        TextLength = VBA.Len(Text)
        If TextLength = 0 Then
            SplitRecords = Empty
            Exit Function
        End If
        ReDim Fields(1 To TextLength + 1)
        ReDim FieldCounts(1 To TextLength + 1)
        ReDim Lines(1 To TextLength + 1)
        Line = 1
        RecordStart = 1
        AtFieldStart = True
        Position = 1

'------------------------------------------------------------------------------
' SCAN
'------------------------------------------------------------------------------
    'Read the text character by character
        Do While Position <= TextLength
            Character = VBA.Mid$(Text, Position, 1)
            If InQuotes Then
                If Character = """" Then
                    If VBA.Mid$(Text, Position + 1, 1) = """" Then
                        Current = Current & """"
                        Position = Position + 1
                    Else
                        InQuotes = False
                    End If
                Else
                    If Character = vbLf Then
                        Line = Line + 1
                    End If
                    Current = Current & Character
                End If
            ElseIf Character = """" And AtFieldStart Then
                InQuotes = True
                AtFieldStart = False
            ElseIf Character = Delimiter Then
                FieldTotal = FieldTotal + 1
                Fields(FieldTotal) = Current
                RecordFields = RecordFields + 1
                Current = vbNullString
                AtFieldStart = True
            ElseIf Character = vbCr Or Character = vbLf Then
                If Character = vbCr And VBA.Mid$(Text, Position + 1, 1) = vbLf Then
                    Position = Position + 1
                End If
                FieldTotal = FieldTotal + 1
                Fields(FieldTotal) = Current
                RecordFields = RecordFields + 1
                RecordCount = RecordCount + 1
                FieldCounts(RecordCount) = RecordFields
                Lines(RecordCount) = RecordStart
                If RecordFields > MostFields Then
                    MostFields = RecordFields
                End If
                Current = vbNullString
                RecordFields = 0
                AtFieldStart = True
                Line = Line + 1
                RecordStart = Line
            Else
                Current = Current & Character
                AtFieldStart = False
            End If
            Position = Position + 1
        Loop
    'Close the last record unless the text ended with its line break
        If RecordFields > 0 Or VBA.Len(Current) > 0 Or InQuotes Then
            FieldTotal = FieldTotal + 1
            Fields(FieldTotal) = Current
            RecordFields = RecordFields + 1
            RecordCount = RecordCount + 1
            FieldCounts(RecordCount) = RecordFields
            Lines(RecordCount) = RecordStart
            If RecordFields > MostFields Then
                MostFields = RecordFields
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Copy the fields into a rectangle, padding short records
        If RecordCount = 0 Then
            SplitRecords = Empty
            Exit Function
        End If
        ReDim Preserve Lines(1 To RecordCount)
        ReDim Result(1 To RecordCount, 1 To MostFields)
        For Record = 1 To RecordCount
            For Field = 1 To MostFields
                If Field <= FieldCounts(Record) Then
                    Result(Record, Field) = Fields(Offset + Field)
                Else
                    Result(Record, Field) = vbNullString
                End If
            Next Field
            Offset = Offset + FieldCounts(Record)
        Next Record
        SplitRecords = Result

End Function

Private Function ChooseDelimiter( _
    ByVal Text As String) As String
'
'------------------------------------------------------------------------------
'                        CHOOSE THE DELIMITER OF A FILE
'------------------------------------------------------------------------------
' PURPOSE
'   The delimiter of the header line, the first line that is not blank,
'   outside quotes: ";" if it holds one, else ",", else vbTab; "," when it
'   holds none.
'
' NOTES
'   A line of spaces, delimiters and quotes only is blank: it is a blank
'   record, which CheckBankRecords skips, and its delimiters are forgotten.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position                As Long         'Next character
    Dim Character               As String       'Character read
    Dim InQuotes                As Boolean      'True inside a quoted field
    Dim Found                   As String       'Delimiters seen on the line, in order of preference
    Dim LineHasText             As Boolean      'True once the line holds other characters

'------------------------------------------------------------------------------
' SCAN THE HEADER LINE
'------------------------------------------------------------------------------
    'Note the delimiters outside quotes up to the end of the first line that
    'is not blank; a blank line is passed over
        For Position = 1 To VBA.Len(Text)
            Character = VBA.Mid$(Text, Position, 1)
            If Character = """" Then
                InQuotes = Not InQuotes
            ElseIf InQuotes Then
                LineHasText = True
            ElseIf Character = vbCr Or Character = vbLf Then
                If LineHasText Then
                    Exit For
                End If
                Found = vbNullString
            ElseIf Character = ";" Or Character = "," Or Character = vbTab Then
                If VBA.InStr(1, Found, Character, vbBinaryCompare) = 0 Then
                    Found = Found & Character
                End If
            ElseIf Character <> " " Then
                LineHasText = True
            End If
        Next Position
    'Prefer the semicolon, then the comma, then the tab
        If VBA.InStr(1, Found, ";", vbBinaryCompare) > 0 Then
            ChooseDelimiter = ";"
        ElseIf VBA.InStr(1, Found, ",", vbBinaryCompare) > 0 Or VBA.Len(Found) = 0 Then
            ChooseDelimiter = ","
        Else
            ChooseDelimiter = vbTab
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                                  CONTRACT
'
'------------------------------------------------------------------------------
'
Public Function CheckBankRecords( _
    ByVal Kind As Long, _
    ByVal Records As Variant, _
    ByRef Lines() As Long, _
    ByRef Loaded As Variant, _
    ByRef LoadedCount As Long, _
    ByRef Rejected As Variant, _
    ByRef RejectedCount As Long) As String
'
'------------------------------------------------------------------------------
'                 CHECK A FILE AGAINST A BANK SHEET'S CONTRACT
'------------------------------------------------------------------------------
' PURPOSE
'   Check the records of a file, or the cells of a sheet read from a
'   workbook, against the column contract of a bank sheet.
'
' WHY THIS EXISTS
'   Nothing may be written to the bank sheet until the whole file is
'   known to load: a refusal must leave the sheet as it was.
'
' INPUTS
'   Kind
'     BF_NETTING or BF_TRANSACTION.
'
'   Records
'     The records, (1 To records, 1 To fields): strings from a text
'     file, or the values of a sheet (numbers stay numbers). Empty when
'     the file holds nothing.
'
'   Lines
'     The line (or sheet row) of each record, (1 To records).
'
'   Loaded
'     Receives the rows to write, (1 To LoadedCount, 1 To the columns of
'     the bank sheet), in the sheet's column order: text as strings,
'     figures as Double, blanks as Empty. Empty when none.
'
'   LoadedCount
'     Receives the number of rows to write.
'
'   Rejected
'     Receives the rows rejected, (1 To RejectedCount, 1 To BR_NCOLS).
'     Empty when none.
'
'   RejectedCount
'     Receives the number of rows rejected.
'
' RETURNS
'   "" when the file loads; otherwise why the whole file is refused.
'
' BEHAVIOR
'   Blank records are skipped. The first record left is the header: each
'   of its fields is matched to a sheet column (MatchHeader); an unknown
'   or repeated header, a header missing over a column that has values,
'   or no ID column refuses the file. Every later record is then checked
'   field by field (CheckRecord). A file with no record after its header
'   is refused.
'
' ERROR POLICY
'   Raises nothing for the content of the file; unexpected errors reach
'   the caller.
'
' DEPENDENCIES
'   SheetHeaders, MatchHeader, CheckRecord, IsBlankRecord
'
' NOTES
'   The amount scale of the sheet is not applied: the figures are loaded
'   as written, in the units the sheet's scale states.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Headers()               As String       'Headers of the bank sheet
    Dim ColumnCount             As Long         'Columns of the bank sheet
    Dim TextColumns             As String       'Sheet columns that hold text, as |n|
    Dim Target()                As Long         'Sheet column of each file field; 0: none
    Dim Used()                  As Boolean      'Sheet columns a header names
    Dim HeaderRecord            As Long         'Record that holds the header
    Dim RecordCount             As Long         'Records of the file
    Dim FieldCount              As Long         'Fields of a record
    Dim Record                  As Long         'Record checked
    Dim Field                   As Long         'Field checked
    Dim Column                  As Long         'Sheet column matched
    Dim HeaderText              As String       'Header of the file, trimmed
    Dim OutRows()               As Variant      'Rows to write
    Dim BadRows()               As Variant      'Rows rejected
    Dim Reason                  As String       'Why a record is rejected
    Dim BadColumn               As String       'Header of the field at fault

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Nothing is loaded or rejected yet
        Loaded = Empty
        Rejected = Empty
        LoadedCount = 0
        RejectedCount = 0
        SheetHeaders Kind, Headers, TextColumns
        ColumnCount = UBound(Headers)
    'An empty file loads nothing
        If Not IsArray(Records) Then
            CheckBankRecords = "the file is empty."
            Exit Function
        End If
        RecordCount = UBound(Records, 1)
        FieldCount = UBound(Records, 2)

'------------------------------------------------------------------------------
' MATCH THE HEADER
'------------------------------------------------------------------------------
    'The first record that is not blank is the header
        For Record = 1 To RecordCount
            If Not IsBlankRecord(Records, Record) Then
                HeaderRecord = Record
                Exit For
            End If
        Next Record
        If HeaderRecord = 0 Then
            CheckBankRecords = "the file is empty."
            Exit Function
        End If
    'Each header names one column of the sheet, once
        ReDim Target(1 To FieldCount)
        ReDim Used(1 To ColumnCount)
        For Field = 1 To FieldCount
            HeaderText = VBA.Trim$(SafeStr(Records(HeaderRecord, Field)))
            If VBA.Len(HeaderText) = 0 Then
                For Record = HeaderRecord + 1 To RecordCount
                    If VBA.Len(VBA.Trim$(SafeStr(Records(Record, Field)))) > 0 Then
                        CheckBankRecords = "column " & Field & " has values on line " & Lines(Record) & _
                            " but no header."
                        Exit Function
                    End If
                Next Record
            Else
                Column = MatchHeader(Kind, Headers, HeaderText)
                If Column = 0 Then
                    CheckBankRecords = "the header '" & HeaderText & "' (column " & Field & ") is not a column of " & _
                        SheetOf(Kind) & "; see the contract in docs/methodology/BANK_FILES.md."
                    Exit Function
                End If
                If Used(Column) Then
                    CheckBankRecords = "the column " & Headers(Column) & " appears twice in the header."
                    Exit Function
                End If
                Used(Column) = True
                Target(Field) = Column
            End If
        Next Field
        If Not Used(1) Then
            CheckBankRecords = "the header has no " & Headers(1) & " column, which every row needs."
            Exit Function
        End If

'------------------------------------------------------------------------------
' CHECK THE RECORDS
'------------------------------------------------------------------------------
    'Check every record after the header; a blank one is skipped
        ReDim OutRows(1 To RecordCount, 1 To ColumnCount)
        ReDim BadRows(1 To RecordCount, 1 To BR_NCOLS)
        For Record = HeaderRecord + 1 To RecordCount
            If Not IsBlankRecord(Records, Record) Then
                Reason = CheckRecord(Records, Record, Target, Headers, TextColumns, OutRows, LoadedCount + 1, _
                    BadColumn)
                If VBA.Len(Reason) = 0 Then
                    LoadedCount = LoadedCount + 1
                Else
                    RejectedCount = RejectedCount + 1
                    BadRows(RejectedCount, BR_LINE) = Lines(Record)
                    BadRows(RejectedCount, BR_COLUMN) = BadColumn
                    BadRows(RejectedCount, BR_REASON) = Reason
                    For Column = 1 To ColumnCount
                        OutRows(LoadedCount + 1, Column) = Empty
                    Next Column
                End If
            End If
        Next Record
    'A header alone loads nothing
        If LoadedCount + RejectedCount = 0 Then
            CheckBankRecords = "the file holds a header and no row of figures."
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows to write and the rows rejected
        If LoadedCount > 0 Then
            Loaded = TrimTable(OutRows, LoadedCount, ColumnCount)
        End If
        If RejectedCount > 0 Then
            Rejected = TrimTable(BadRows, RejectedCount, BR_NCOLS)
        End If
        CheckBankRecords = vbNullString

End Function

Private Function CheckRecord( _
    ByRef Records As Variant, _
    ByVal Record As Long, _
    ByRef Target() As Long, _
    ByRef Headers() As String, _
    ByVal TextColumns As String, _
    ByRef OutRows() As Variant, _
    ByVal OutRow As Long, _
    ByRef BadColumn As String) As String
'
'------------------------------------------------------------------------------
'                       CHECK ONE RECORD OF A BANK FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Check the fields of one record and write them to row OutRow of
'   OutRows; return why the record is rejected, or "".
'
' WHY THIS EXISTS
'   Each field is checked by the type of the sheet column it goes to.
'
' INPUTS
'   Records, Record
'     The records and the one checked.
'
'   Target
'     The sheet column of each field; 0 for a field without a header.
'
'   Headers, TextColumns
'     The sheet headers and the columns that hold text, as |n|.
'
'   OutRows, OutRow
'     Where the values go.
'
'   BadColumn
'     Receives the header of the field at fault; "" for the row.
'
' RETURNS
'   "" when the record loads; otherwise the reason.
'
' BEHAVIOR
'   A workbook's error value is refused in any field; a text field is
'   trimmed and may not start with "="; a figure must be blank or a number
'   (ParseNumber); a field without a header must be blank; the ID may not
'   be blank.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ParseNumber, DescribeField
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
    Dim Field                   As Long         'Field checked
    Dim Column                  As Long         'Its sheet column
    Dim Value                   As Variant      'Its value
    Dim FieldText               As String       'Its text, trimmed
    Dim Number                  As Double       'Its number

'------------------------------------------------------------------------------
' CHECK THE FIELDS
'------------------------------------------------------------------------------
    'Each field by the type of its column
        BadColumn = vbNullString
        For Field = 1 To UBound(Target)
            Value = Records(Record, Field)
            Column = Target(Field)
            If IsError(Value) Then
                If Column > 0 Then
                    BadColumn = Headers(Column)
                End If
                CheckRecord = "an error value in column " & Field & " (such as #N/A or #VALUE!) is not " & _
                    "loaded; correct it in the file."
                Exit Function
            End If
            If IsNumeric(Value) And Not VarType(Value) = vbString Then
                FieldText = VBA.Trim$(VBA.Str$(Value))
            Else
                FieldText = VBA.Trim$(SafeStr(Value))
            End If
            If Column = 0 Then
                If VBA.Len(FieldText) > 0 Then
                    CheckRecord = "a value in column " & Field & ", which has no header: " & _
                        DescribeField(FieldText) & "."
                    Exit Function
                End If
            ElseIf VBA.Len(FieldText) = 0 Then
                OutRows(OutRow, Column) = Empty
            ElseIf VBA.InStr(1, TextColumns, "|" & Column & "|", vbBinaryCompare) > 0 Then
                If VBA.Left$(FieldText, 1) = "=" Then
                    BadColumn = Headers(Column)
                    CheckRecord = "a formula is not loaded: " & DescribeField(FieldText) & "."
                    Exit Function
                End If
                OutRows(OutRow, Column) = FieldText
            ElseIf VarType(Value) = vbDouble Or VarType(Value) = vbCurrency Or VarType(Value) = vbInteger Or _
                    VarType(Value) = vbLong Or VarType(Value) = vbSingle Then
                OutRows(OutRow, Column) = VBA.CDbl(Value)
            ElseIf ParseNumber(FieldText, Number) Then
                OutRows(OutRow, Column) = Number
            Else
                BadColumn = Headers(Column)
                CheckRecord = "not a number: " & DescribeField(FieldText) & " (write it with digits, an " & _
                    "optional sign and one decimal point or comma)."
                Exit Function
            End If
        Next Field
    'Every row needs its ID
        If VBA.Len(SafeStr(OutRows(OutRow, 1))) = 0 Then
            BadColumn = Headers(1)
            CheckRecord = "no " & Headers(1) & "."
            Exit Function
        End If
        CheckRecord = vbNullString

End Function

Private Function ParseNumber( _
    ByVal FieldText As String, _
    ByRef Number As Double) As Boolean
'
'------------------------------------------------------------------------------
'                         READ A NUMBER OF A BANK FILE
'------------------------------------------------------------------------------
' PURPOSE
'   True, with the number, when the text is an optional sign, digits and
'   at most one decimal separator (a point or a comma).
'
' NOTES
'   Val reads a point whatever the locale, so a comma is turned into one.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position                As Long         'Character checked
    Dim Character               As String       'Its text
    Dim Digits                  As Long         'Digits seen
    Dim Separators              As Long         'Decimal separators seen
    Dim Body                    As String       'The text without its sign

'------------------------------------------------------------------------------
' CHECK THE FORM
'------------------------------------------------------------------------------
    'An optional sign, then digits and at most one separator
        Body = FieldText
        If VBA.Left$(Body, 1) = "-" Or VBA.Left$(Body, 1) = "+" Then
            Body = VBA.Mid$(Body, 2)
        End If
        For Position = 1 To VBA.Len(Body)
            Character = VBA.Mid$(Body, Position, 1)
            If Character >= "0" And Character <= "9" Then
                Digits = Digits + 1
            ElseIf Character = "." Or Character = "," Then
                Separators = Separators + 1
            Else
                Exit Function
            End If
        Next Position
        If Digits = 0 Or Separators > 1 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Convert with the separator as a point
        Number = Val(VBA.Replace(FieldText, ",", "."))
        If VBA.Left$(FieldText, 1) = "+" Then
            Number = Val(VBA.Replace(VBA.Mid$(FieldText, 2), ",", "."))
        End If
        ParseNumber = True

End Function

Private Function MatchHeader( _
    ByVal Kind As Long, _
    ByRef Headers() As String, _
    ByVal HeaderText As String) As Long
'
'------------------------------------------------------------------------------
'                      FIND THE SHEET COLUMN OF A HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   The sheet column a file header names, by the sheet's header or by an
'   alias of the contract, compared as HeaderKey; 0 when none.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Aliases()               As String       'Aliases of each sheet column
    Dim Names()                 As String       'Aliases of one column
    Dim Column                  As Long         'Column compared
    Dim NameIndex               As Long         'Alias compared
    Dim Key                     As String       'The header, as a key

'------------------------------------------------------------------------------
' MATCH
'------------------------------------------------------------------------------
    'The sheet's own header, then the aliases of the column
        Key = HeaderKey(HeaderText)
        If Kind = BF_NETTING Then
            Aliases = VBA.Split(BN_FILE_ALIASES, ";")
        Else
            Aliases = VBA.Split(BT_FILE_ALIASES, ";")
        End If
        For Column = 1 To UBound(Headers)
            If HeaderKey(Headers(Column)) = Key Then
                MatchHeader = Column
                Exit Function
            End If
            Names = VBA.Split(Aliases(Column - 1), "|")
            For NameIndex = LBound(Names) To UBound(Names)
                If HeaderKey(Names(NameIndex)) = Key Then
                    MatchHeader = Column
                    Exit Function
                End If
            Next NameIndex
        Next Column

End Function

Private Function HeaderKey( _
    ByVal HeaderText As String) As String
'
'------------------------------------------------------------------------------
'                               KEY OF A HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   A header in lower case with only its letters and digits, so that
'   "Sum E (lent)", "sum_e_lent" and "SUM E LENT" give one key.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position                As Long         'Character read
    Dim Character               As String       'Its text
    Dim Lower                   As String       'The header in lower case

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the letters and digits
        Lower = VBA.LCase$(HeaderText)
        For Position = 1 To VBA.Len(Lower)
            Character = VBA.Mid$(Lower, Position, 1)
            If (Character >= "a" And Character <= "z") Or (Character >= "0" And Character <= "9") Then
                HeaderKey = HeaderKey & Character
            End If
        Next Position

End Function

Public Function BankTextColumns( _
    ByVal Kind As Long) As String
'
'------------------------------------------------------------------------------
'                         TEXT COLUMNS OF A BANK SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   The text columns of a bank sheet, as |n|n|: its IDs and its comment.
'
' WHY THIS EXISTS
'   The check of a file reads them as text, and the load formats them as
'   text before writing, so that an ID such as 00123 stays text.
'
' INPUTS
'   Kind
'     BF_NETTING or BF_TRANSACTION.
'
' RETURNS
'   "|n|n|" with each text column of the sheet, by its number from 1.
'
' BEHAVIOR
'   Reads the column numbers of CORE_Config.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_Config: BN_ID, BN_COMMENT, BT_ID, BT_NS, BT_COMMENT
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
    'The ID columns and the comment of the sheet
        If Kind = BF_NETTING Then
            BankTextColumns = "|" & BN_ID & "|" & BN_COMMENT & "|"
        Else
            BankTextColumns = "|" & BT_ID & "|" & BT_NS & "|" & BT_COMMENT & "|"
        End If

End Function

Private Sub SheetHeaders( _
    ByVal Kind As Long, _
    ByRef Headers() As String, _
    ByRef TextColumns As String)
'
'------------------------------------------------------------------------------
'                           HEADERS OF A BANK SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Fill Headers with the headers of the bank sheet, (1 To columns), and
'   TextColumns with its text columns as |n|.
'
' NOTES
'   A Sub filling an array, not a function returning one: LibreOffice
'   Basic, which runs the regression suites, cannot declare a function
'   As String().
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Source()                As String       'Headers, from 0
    Dim Column                  As Long         'Column copied

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The layout of the sheet, as CORE_Config gives it
        If Kind = BF_NETTING Then
            Source = VBA.Split(BN_HEADERS, "|")
        Else
            Source = VBA.Split(BT_HEADERS, "|")
        End If
        TextColumns = BankTextColumns(Kind)
        ReDim Headers(1 To UBound(Source) + 1)
        For Column = 1 To UBound(Source) + 1
            Headers(Column) = Source(Column - 1)
        Next Column

End Sub

Private Function SheetOf( _
    ByVal Kind As Long) As String
'
'------------------------------------------------------------------------------
'                             NAME OF A BANK SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   The bank sheet a kind of file is loaded into.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'One sheet per kind
        If Kind = BF_NETTING Then
            SheetOf = SH_BANKNS
        Else
            SheetOf = SH_BANKTX
        End If

End Function

Private Function IsBlankRecord( _
    ByRef Records As Variant, _
    ByVal Record As Long) As Boolean
'
'------------------------------------------------------------------------------
'                        TELL WHETHER A RECORD IS BLANK
'------------------------------------------------------------------------------
' PURPOSE
'   True when every field of the record is empty or spaces.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Field                   As Long         'Field read

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Stop at the first field with a value
        For Field = 1 To UBound(Records, 2)
            If VBA.Len(VBA.Trim$(SafeStr(Records(Record, Field)))) > 0 Then
                Exit Function
            End If
        Next Field
        IsBlankRecord = True

End Function

Private Function DescribeField( _
    ByVal FieldText As String) As String
'
'------------------------------------------------------------------------------
'                        DESCRIBE A FIELD IN A MESSAGE
'------------------------------------------------------------------------------
' PURPOSE
'   The field quoted, cut to 40 characters.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Quote it, cut when long
        If VBA.Len(FieldText) > 40 Then
            DescribeField = "'" & VBA.Left$(FieldText, 40) & "...'"
        Else
            DescribeField = "'" & FieldText & "'"
        End If

End Function

Private Function TrimTable( _
    ByRef Source() As Variant, _
    ByVal Filled As Long, _
    ByVal ColumnCount As Long) As Variant
'
'------------------------------------------------------------------------------
'                       KEEP THE FILLED ROWS OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   The first Filled rows of a table, (1 To Filled, 1 To ColumnCount).
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result()                As Variant      'Rows kept
    Dim RowIndex                As Long         'Row copied
    Dim Column                  As Long         'Column copied

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Copy the filled rows
        ReDim Result(1 To Filled, 1 To ColumnCount)
        For RowIndex = 1 To Filled
            For Column = 1 To ColumnCount
                Result(RowIndex, Column) = Source(RowIndex, Column)
            Next Column
        Next RowIndex
        TrimTable = Result

End Function
