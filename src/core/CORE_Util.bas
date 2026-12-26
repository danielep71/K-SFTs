Attribute VB_Name = "CORE_Util"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Util
'------------------------------------------------------------------------------
' PURPOSE
'   Provide the small helpers the engine uses everywhere: tolerant conversion
'   of cell values to text, numbers, dates and Booleans; keyed lookups built
'   on a VBA Collection; the test of a row of an input block; and a text
'   hash. The sheet helpers are in M_Sheets (#249).
'
' WHY THIS EXISTS
'   Cell values reach the engine as Variants that may hold error values,
'   blanks or loosely typed text. One set of helpers converts them the same
'   way for every caller.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides these helpers:
'     - conversions: SafeStr, UTxt, IsBlankCell, IsNum, ToDbl, ToSerial,
'       TryBool, TryDbl, Max2, Min2
'     - keyed lookups: KeyIndex, KeyAdd
'     - block helper: RowHasData
'     - hashing: TextHash
'
' ERROR POLICY
'   Conversions never raise: an error value, blank or unusable input returns
'   the documented default. KeyIndex contains the expected lookup error and
'   reports "not found" instead. Every other error propagates to the
'   caller.
'
' DEPENDENCIES
'   VBA runtime only; no Excel object.
'
' NOTES
'   Keyed lookups use a VBA Collection, so no Scripting.Dictionary reference
'   is needed.
'
' PUBLIC SURFACE
'   None outside this VBA project. Every procedure is Public for in-project use
'   by the core and the workbook modules; Option Private Module keeps them
'   off the supported external surface.
'
' STATE OWNERSHIP
'   Stateless.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                                 CONVERSIONS
'
'------------------------------------------------------------------------------
'

Public Function SafeStr( _
    ByVal Content As Variant) As String
'
'------------------------------------------------------------------------------
'                           CONVERT A VALUE TO TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Convert a cell value to trimmed text without failing on error values.
'
' WHY THIS EXISTS
'   CStr raises on an error value, so raw cell values cannot be passed to it
'   directly.
'
' INPUTS
'   Content
'     Any cell value, including #N/A, #VALUE! and other error values.
'
' RETURNS
'   The trimmed text of Content; an empty string for an error value, Empty
'   or Null.
'
' BEHAVIOR
'   Maps an error value, Empty and Null to an empty string before
'   converting; any other value is converted with CStr and trimmed.
'
' ERROR POLICY
'   Does not raise for a cell value: error values, Empty and Null never
'   reach CStr.
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Map error values, Empty and Null to an empty string before converting
        If IsError(Content) Then
            SafeStr = vbNullString
        ElseIf IsEmpty(Content) Or IsNull(Content) Then
            SafeStr = vbNullString
        Else
            SafeStr = VBA.Trim$(VBA.CStr(Content))
        End If

End Function

Public Function UTxt( _
    ByVal Content As Variant) As String
'
'------------------------------------------------------------------------------
'                      CONVERT A VALUE TO UPPER-CASE TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Convert a cell value to trimmed upper-case text, so that codes such as
'   "lent", "Lent" and " LENT " compare equal.
'
' WHY THIS EXISTS
'   Codes typed in input cells differ in case and surrounding spaces; the
'   callers compare them in one normalized form.
'
' INPUTS
'   Content
'     Any cell value.
'
' RETURNS
'   UCase$ of SafeStr(Content).
'
' BEHAVIOR
'   Converts Content with SafeStr and upper-cases the result.
'
' ERROR POLICY
'   Does not raise for a cell value (see SafeStr).
'
' DEPENDENCIES
'   SafeStr
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Upper-case the trimmed text
        UTxt = VBA.UCase$(SafeStr(Content))

End Function

Public Function IsBlankCell( _
    ByVal Content As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                            TEST A VALUE FOR BLANK
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a cell value is empty or contains only spaces.
'
' WHY THIS EXISTS
'   Gives every caller one definition of a blank cell, built on SafeStr.
'
' INPUTS
'   Content
'     Any cell value. An error value counts as blank.
'
' RETURNS
'   True when SafeStr(Content) is empty.
'
' BEHAVIOR
'   Converts Content with SafeStr and tests the length of the result.
'
' ERROR POLICY
'   Does not raise for a cell value (see SafeStr).
'
' DEPENDENCIES
'   SafeStr
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Blank when the trimmed text is empty
        IsBlankCell = (VBA.Len(SafeStr(Content)) = 0)

End Function

Public Function IsNum( _
    ByVal Content As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                          TEST A VALUE FOR A NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a cell value can be used as a number.
'
' WHY THIS EXISTS
'   IsNumeric alone treats Empty as numeric, so Empty and blank strings
'   have to be rejected first.
'
' INPUTS
'   Content
'     Any cell value.
'
' RETURNS
'   False for an error value, Empty or a blank string; otherwise
'   IsNumeric(Content).
'
' BEHAVIOR
'   Rejects an error value and Empty, requires a String to be non-blank,
'   and leaves every other value to IsNumeric.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Reject error values, Empty and blank strings before IsNumeric
        If IsError(Content) Or IsEmpty(Content) Then
            IsNum = False
        ElseIf VarType(Content) = vbString Then
            IsNum = (VBA.Len(VBA.Trim$(Content)) > 0) And IsNumeric(Content)
        Else
            IsNum = IsNumeric(Content)
        End If

End Function

Public Function ToDbl( _
    ByVal Content As Variant, _
    Optional ByVal Fallback As Double = 0#) As Double
'
'------------------------------------------------------------------------------
'                         CONVERT A VALUE TO A DOUBLE
'------------------------------------------------------------------------------
' PURPOSE
'   Convert a cell value to a Double, falling back to a default.
'
' WHY THIS EXISTS
'   Lets a caller read a numeric cell in one call, with the default of its
'   choice for a value that is not a usable number. TryDbl is the strict
'   reader that reports such a value instead.
'
' INPUTS
'   Content
'     Any cell value.
'
'   Fallback
'     Value returned when Content is not a usable number; 0 by default.
'
' RETURNS
'   CDbl(Content) when IsNum(Content); otherwise Fallback.
'
' BEHAVIOR
'   Tests Content with IsNum and converts it, or returns Fallback.
'
' ERROR POLICY
'   Does not raise for a cell value.
'
' DEPENDENCIES
'   IsNum
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Convert a usable number, otherwise return the fallback
        If IsNum(Content) Then
            ToDbl = VBA.CDbl(Content)
        Else
            ToDbl = Fallback
        End If

End Function

Public Function ToSerial( _
    ByVal Content As Variant) As Double
'
'------------------------------------------------------------------------------
'                       CONVERT A VALUE TO A DATE SERIAL
'------------------------------------------------------------------------------
' PURPOSE
'   Convert a cell value to a date serial number.
'
' WHY THIS EXISTS
'   Text such as 31/03/2027 or 03/31/2027 means different dates under
'   different Windows regional settings, so only an ISO text date is read.
'
' INPUTS
'   Content
'     A date, a number already holding a serial, or text in the ISO form
'     yyyy-mm-dd. Other text, such as 31/03/2027, 03/31/2027 or a serial
'     written as text, is not read: its meaning depends on the Windows
'     regional settings.
'
' RETURNS
'   The date serial as a Double; -1 when Content is missing or not a date.
'
' BEHAVIOR
'   Starts from the "missing" marker -1 and replaces it only when Content
'   is usable:
'     - an error value or Empty stays -1
'     - a Date is converted with CDbl
'     - text must match yyyy-mm-dd and name a calendar date: 2027-02-30
'       is not rolled into March
'     - any other numeric value is taken as a serial
'   Text is tested before numbers: IsNum accepts numeric text such as
'   "47756", which is not a yyyy-mm-dd date.
'
' ERROR POLICY
'   Does not raise for a cell value: unusable input returns -1.
'
' DEPENDENCIES
'   IsNum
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
    Const PROC_NAME             As String = "CORE_Util.ToSerial"

    Dim Trimmed                 As String       'Trimmed text of Content
    Dim YearPart                As Long         'Year of an ISO text date
    Dim MonthPart               As Long         'Month of an ISO text date
    Dim DayPart                 As Long         'Day of an ISO text date
    Dim CalendarDate            As Date         'The ISO text date, built from the three parts

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Start from the "missing" marker
        ToSerial = -1#
    'Leave an error value or Empty as missing
        If IsError(Content) Or IsEmpty(Content) Then
            Exit Function
        End If
    'Read a date, an ISO text date (a calendar date only) or a serial
        If VarType(Content) = vbDate Then
            ToSerial = VBA.CDbl(Content)
        ElseIf VarType(Content) = vbString Then
            Trimmed = VBA.Trim$(Content)
            If Not Trimmed Like "####-##-##" Then
                Exit Function
            End If
            YearPart = VBA.CLng(VBA.Left$(Trimmed, 4))
            MonthPart = VBA.CLng(VBA.Mid$(Trimmed, 6, 2))
            DayPart = VBA.CLng(VBA.Right$(Trimmed, 2))
            If YearPart < 1900 Or MonthPart < 1 Or MonthPart > 12 Or _
                DayPart < 1 Or DayPart > 31 Then
                Exit Function
            End If
            CalendarDate = DateSerial(YearPart, MonthPart, DayPart)
            If Month(CalendarDate) = MonthPart And Day(CalendarDate) = DayPart Then
                ToSerial = VBA.CDbl(CalendarDate)
            End If
        ElseIf IsNum(Content) Then
            ToSerial = VBA.CDbl(Content)
        End If

End Function

Public Function TryBool( _
    ByVal Content As Variant, _
    ByVal Fallback As Boolean, _
    ByRef Result As Boolean) As Boolean
'
'------------------------------------------------------------------------------
'                       READ A YES OR NO VALUE STRICTLY
'------------------------------------------------------------------------------
' PURPOSE
'   Read a Y/N style cell value strictly: an unrecognised value is
'   reported instead of silently taking the default.
'
' WHY THIS EXISTS
'   A mistyped flag must not silently take the default.
'
' INPUTS
'   Content
'     A Boolean, blank, or text such as Y, YES, TRUE, 1, N, NO, FALSE, 0
'     (and the Italian VERO, SI, FALSO).
'
'   Fallback
'     Value used when Content is blank.
'
'   Result
'     Receives the value read.
'
' RETURNS
'   True with Result set when Content is blank or recognised; False for an
'   error value or unrecognised text, with Result left as Fallback.
'
' BEHAVIOR
'   Sets Result to Fallback, rejects an error value, takes a Boolean as it
'   is, and otherwise matches UTxt(Content) against the recognised words.
'
' ERROR POLICY
'   Does not raise for a cell value: an unreadable value returns False.
'
' DEPENDENCIES
'   UTxt
'
' NOTES
'   The words are compared through UTxt, so case and surrounding spaces do
'   not matter.
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Start from the fallback
        Result = Fallback
    'Report an error value as unreadable
        If IsError(Content) Then
            Exit Function
        End If
    'Take a Boolean as it is
        If VarType(Content) = vbBoolean Then
            Result = Content
            TryBool = True
            Exit Function
        End If
    'Match blank text and the recognised words
        Select Case UTxt(Content)
            Case vbNullString
                TryBool = True
            Case "Y", "YES", "TRUE", "1", "VERO", "SI"
                Result = True
                TryBool = True
            Case "N", "NO", "FALSE", "0", "FALSO"
                Result = False
                TryBool = True
            Case Else
                'Leave unrecognised text reported as unreadable
        End Select

End Function

Public Function TryDbl( _
    ByVal Content As Variant, _
    ByVal Fallback As Double, _
    ByRef Result As Double) As Boolean
'
'------------------------------------------------------------------------------
'                            READ A NUMBER STRICTLY
'------------------------------------------------------------------------------
' PURPOSE
'   Read a numeric cell value strictly: unlike ToDbl, text that is not a
'   number is reported instead of silently taking the default.
'
' WHY THIS EXISTS
'   A mistyped number must not silently take the default.
'
' INPUTS
'   Content
'     A number, blank, or anything else.
'
'   Fallback
'     Value used when Content is blank.
'
'   Result
'     Receives the value read.
'
' RETURNS
'   True with Result set when Content is blank or a usable number; False
'   for an error value or non-numeric text, with Result left as Fallback.
'
' BEHAVIOR
'   Sets Result to Fallback, rejects an error value, accepts a blank value,
'   and converts a usable number with CDbl.
'
' ERROR POLICY
'   Does not raise for a cell value: an unreadable value returns False.
'
' DEPENDENCIES
'   IsBlankCell, IsNum
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Start from the fallback
        Result = Fallback
    'Report an error value as unreadable
        If IsError(Content) Then
            Exit Function
        End If
    'Accept a blank value and read a usable number
        If IsBlankCell(Content) Then
            TryDbl = True
        ElseIf IsNum(Content) Then
            Result = VBA.CDbl(Content)
            TryDbl = True
        End If

End Function

Public Function Max2( _
    ByVal FirstValue As Double, _
    ByVal SecondValue As Double) As Double
'
'------------------------------------------------------------------------------
'                       RETURN THE LARGER OF TWO NUMBERS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the larger of two numbers.
'
' WHY THIS EXISTS
'   Gives callers a plain VBA maximum of two Doubles.
'
' INPUTS
'   FirstValue
'     First number.
'
'   SecondValue
'     Second number.
'
' RETURNS
'   The larger value; SecondValue when the two are equal.
'
' BEHAVIOR
'   Compares the two values.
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
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Return the larger value
        If FirstValue > SecondValue Then
            Max2 = FirstValue
        Else
            Max2 = SecondValue
        End If

End Function

Public Function Min2( _
    ByVal FirstValue As Double, _
    ByVal SecondValue As Double) As Double
'
'------------------------------------------------------------------------------
'                      RETURN THE SMALLER OF TWO NUMBERS
'------------------------------------------------------------------------------
' PURPOSE
'   Return the smaller of two numbers.
'
' WHY THIS EXISTS
'   Gives callers a plain VBA minimum of two Doubles.
'
' INPUTS
'   FirstValue
'     First number.
'
'   SecondValue
'     Second number.
'
' RETURNS
'   The smaller value; SecondValue when the two are equal.
'
' BEHAVIOR
'   Compares the two values.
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
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Return the smaller value
        If FirstValue < SecondValue Then
            Min2 = FirstValue
        Else
            Min2 = SecondValue
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                                KEYED LOOKUPS
'
'------------------------------------------------------------------------------
'

Public Function KeyIndex( _
    ByVal Lookup As Collection, _
    ByVal Key As String) As Long
'
'------------------------------------------------------------------------------
'                            LOOK UP A KEYED INDEX
'------------------------------------------------------------------------------
' PURPOSE
'   Look up the array index stored under a key.
'
' WHY THIS EXISTS
'   A VBA Collection raises for a missing key; callers need a plain
'   "not found" result instead.
'
' INPUTS
'   Lookup
'     A Collection filled by KeyAdd.
'
'   Key
'     Lookup key; compared case-insensitively.
'
' RETURNS
'   The stored 1-based index; 0 when the key is not present.
'
' BEHAVIOR
'   Reads the upper-cased key, as KeyAdd stores it, with errors suppressed,
'   then reports a failed or Empty read as 0.
'
' ERROR POLICY
'   Collection.Item raises for a missing key. That single expected error is
'   cleared and reported as 0; an Empty result, which some VBA hosts return
'   instead of raising, is reported as 0 too (stored values are 1 or more).
'
' DEPENDENCIES
'   VBA Collection; KeyAdd stores the keys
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
    Const PROC_NAME             As String = "CORE_Util.KeyIndex"

    Dim Stored                  As Variant      'Value stored under the key

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
    'Read the key upper-cased, as KeyAdd stores it, trapping a missing key
        On Error Resume Next
        Stored = Lookup.Item(VBA.UCase$(Key))
    'Report a missing key or an Empty value as 0
        If Err.Number <> 0 Or IsEmpty(Stored) Then
            Err.Clear
            KeyIndex = 0
        Else
            KeyIndex = VBA.CLng(Stored)
        End If
    'Restore normal error handling
        On Error GoTo 0

End Function

Public Sub KeyAdd( _
    ByVal Lookup As Collection, _
    ByVal Key As String, _
    ByVal Position As Long)
'
'------------------------------------------------------------------------------
'                             STORE A KEYED INDEX
'------------------------------------------------------------------------------
' PURPOSE
'   Store an array index under a key.
'
' WHY THIS EXISTS
'   Keeps the upper-case key convention that KeyIndex relies on in one
'   place.
'
' INPUTS
'   Lookup
'     The Collection used as the index.
'
'   Key
'     Lookup key; stored upper-case.
'
'   Position
'     1-based position of the item in its array.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds Position to Lookup under the upper-cased key.
'
' ERROR POLICY
'   Raises the Collection's duplicate-key error if the key already exists;
'   callers check with KeyIndex first.
'
' DEPENDENCIES
'   VBA Collection
'
' NOTES
'   None
'
' UPDATED
'   2026-10-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' STORE
'------------------------------------------------------------------------------
    'Add the position under the upper-cased key
        Lookup.Add Position, VBA.UCase$(Key)

End Sub

'
'------------------------------------------------------------------------------
'
'                                BLOCK HELPERS
'
'------------------------------------------------------------------------------
'

Public Function RowHasData( _
    ByRef Block As Variant, _
    ByVal RowIndex As Long, _
    ByVal ColumnCount As Long, _
    ByVal IgnoredColumn As Long) As Boolean
'
'------------------------------------------------------------------------------
'                          TEST A BLOCK ROW FOR DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a row of an input block holds any value.
'
' WHY THIS EXISTS
'   Rows with no value are skipped, whichever column holds the data.
'
' INPUTS
'   Block
'     A 2-D input block.
'
'   RowIndex
'     The row in it.
'
'   ColumnCount
'     Columns to check.
'
'   IgnoredColumn
'     A column that does not count as data; 0 for none.
'
' RETURNS
'   True when a column other than IgnoredColumn holds a non-blank value;
'   False otherwise.
'
' BEHAVIOR
'   Tests columns 1 to ColumnCount with IsBlankCell and stops at the first
'   non-blank one.
'
' ERROR POLICY
'   Does not raise for a cell value. A RowIndex or ColumnCount outside
'   Block raises "Subscript out of range" to the caller.
'
' DEPENDENCIES
'   IsBlankCell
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
    Const PROC_NAME             As String = "CORE_Util.RowHasData"

    Dim Col                     As Long         'Column

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Stop at the first non-blank column outside the ignored one
        For Col = 1 To ColumnCount
            If Col <> IgnoredColumn Then
                If Not IsBlankCell(Block(RowIndex, Col)) Then
                    RowHasData = True
                    Exit Function
                End If
            End If
        Next Col

End Function

'
'------------------------------------------------------------------------------
'
'                                   HASHING
'
'------------------------------------------------------------------------------
'

Public Function TextHash(ByVal Content As String) As String

'
'------------------------------------------------------------------------------
'                       HASH A TEXT TO EIGHT HEX DIGITS
'------------------------------------------------------------------------------
' PURPOSE
'   Return a short fingerprint of Content: eight hexadecimal digits that
'   change when the text changes.
'
' WHY THIS EXISTS
'   Download prices keeps the fingerprint of the FX table it wrote, and a
'   run compares it with the table, to tell downloaded rates from edited
'   ones (#397). It detects edits; it is not a cryptographic hash.
'
' INPUTS
'   Content
'     The text to hash.
'
' RETURNS
'   Eight upper-case hexadecimal digits; "00000000" for an empty text.
'
' BEHAVIOR
'   A polynomial hash of the UTF-16 bytes of the text, base 131, modulo the
'   prime 2^31 - 1, three bytes at a time so that every intermediate value
'   stays exact in a Double.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The same text gives the same digits in every Excel, whatever the
'   locale.
'
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.TextHash"
    Const HASH_MODULUS          As Double = 2147483647#     'Prime 2^31 - 1
    Const HASH_BASE             As Double = 131#            'Multiplier per byte

    Dim Bytes()                 As Byte         'UTF-16 bytes of the text
    Dim Hash                    As Double       'Running hash, 0 to HASH_MODULUS - 1
    Dim ByteCount               As Long         'Bytes of the text
    Dim GroupEnd                As Long         'First byte after the last whole group of three
    Dim ByteIndex               As Long         'Byte being added

'------------------------------------------------------------------------------
' HASH
'------------------------------------------------------------------------------
    'An empty text has no bytes
        If VBA.Len(Content) = 0 Then
            TextHash = "00000000"
            Exit Function
        End If
    'Whole groups of three bytes, one modulus each
        Bytes = Content
        ByteCount = UBound(Bytes) + 1
        GroupEnd = ByteCount - ByteCount Mod 3
        For ByteIndex = 0 To GroupEnd - 1 Step 3
            Hash = ((Hash * HASH_BASE + Bytes(ByteIndex)) * HASH_BASE + Bytes(ByteIndex + 1)) * HASH_BASE + _
                Bytes(ByteIndex + 2)
            Hash = Hash - VBA.Int(Hash / HASH_MODULUS) * HASH_MODULUS
        Next ByteIndex
    'The last one or two bytes, one at a time
        For ByteIndex = GroupEnd To ByteCount - 1
            Hash = Hash * HASH_BASE + Bytes(ByteIndex)
            Hash = Hash - VBA.Int(Hash / HASH_MODULUS) * HASH_MODULUS
        Next ByteIndex
        TextHash = VBA.Right$("0000000" & VBA.Hex$(VBA.CLng(Hash)), 8)

End Function
