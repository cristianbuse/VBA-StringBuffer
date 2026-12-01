Attribute VB_Name = "TestStringBuffer"
Option Explicit
Option Compare Binary
Option Private Module

Private Const invalidCallErr As Long = 5
Private Const subscriptOutOfRangeErr As Long = 9
Private Const outOfStringSpaceErr As Long = 14

Private Const MIN_LONG As Long = &H80000000
Private Const MAX_LONG As Long = &H7FFFFFFF

Public Sub RunAllStringBufferTests()
    TestEmpty
    TestAppend
    TestValue
    TestEnsureCapacity
    TestInsert
    TestInsertB
    TestDelete
    TestDeleteB
    TestReplace
    TestReplaceB
    TestOverwrite
    TestOverwriteB
    TestSubstitute
    TestSubstituteB
    TestSubstring
    TestSubstringB
    TestReverse
    TestReverseB
    TestReset
    TestOddBytes
    TestUTF8
    TestOverflow
    TestBoundary
    TestMixed
    Debug.Print "Finished running StringBuffer tests at " & Now()
End Sub

Private Sub TestEmpty()
    Dim b As New StringBuffer
    '
    Debug.Assert b.Length = 0
    Debug.Assert b.LengthB = 0
    Debug.Assert b.Capacity = 0
    Debug.Assert b.CapacityB = 0
    Debug.Assert b.Value = vbNullString
    Debug.Assert b = vbNullString
    Debug.Assert StrPtr(b.Value) = 0
    '
    'No-op
    b.Append vbNullString
    b.Delete 1, 0
    b.DeleteB 1, 0
    b.Reverse
    b.ReverseB
    b.Reset
    b.Insert 1, vbNullString
    b.InsertB 1, vbNullString
    b.Substring 1, 0
    b.SubstringB 1, 0
    Debug.Assert b.Length = 0
    Debug.Assert b.LengthB = 0
    Debug.Assert b.Capacity = 0
    Debug.Assert b.CapacityB = 0
    '
    On Error Resume Next
    b.Replace 1, 0, "x"
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.ReplaceB 1, 0, "x"
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.Overwrite 1, "x"
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.OverwriteB 1, "x"
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    On Error GoTo 0
End Sub

Private Sub TestAppend()
    Dim b As New StringBuffer
    Dim i As Long
    '
    b.Append "Hello"
    Debug.Assert b.Length = 5
    Debug.Assert b.LengthB = 10
    Debug.Assert b.Value = "Hello"
    Debug.Assert b = "Hello"
    Debug.Assert b <> "hello"
    '
    b.Append vbNullString
    Debug.Assert b.Length = 5
    '
    b.Append ", World!"
    Debug.Assert b.Value = "Hello, World!"
    Debug.Assert b.Length = 13
    Debug.Assert b.LengthB = 26
    '
    b.Append b.Value
    Debug.Assert b.Value = "Hello, World!Hello, World!"
    Debug.Assert b.Length = 26
    '
    b.Reset
    b.Append "A" & vbNullChar & "B"
    Debug.Assert b.Length = 3
    Debug.Assert b.LengthB = 6
    Debug.Assert b.Value = "A" & vbNullChar & "B"
    '
    b.Reset
    Dim expected() As Byte: ReDim expected(0 To 255)
    For i = 0 To 255
        expected(i) = i
        b.Append ChrB$(i)
        Debug.Assert b.LengthB = i + 1
        Debug.Assert b.Length = (i + 1) \ 2
    Next i
    Debug.Assert b.Value = CStr(expected)
    '
    b.Reset
    Const n As Long = 5000
    For i = 1 To n
        b.Append "A"
    Next i
    Debug.Assert b.Length = n
    Debug.Assert b.LengthB = n * 2
    Debug.Assert b.Value = String$(n, "A")
End Sub

Private Sub TestValue()
    Dim b As New StringBuffer
    Dim s As String
    Dim savedCapB As Long
    '
    b.Value = "ABCDEF"
    Debug.Assert b.Value = "ABCDEF"
    Debug.Assert b.Length = 6
    Debug.Assert b.LengthB = 12
    savedCapB = b.CapacityB
    '
    'Reuse allocated capacity
    b.Value = "XY"
    Debug.Assert b.Value = "XY"
    Debug.Assert b.Length = 2
    Debug.Assert b.LengthB = 4
    Debug.Assert b.CapacityB = savedCapB
    b.Value = vbNullString
    Debug.Assert LenB(b.Value) = 0
    Debug.Assert b.Length = 0
    Debug.Assert b.LengthB = 0
    Debug.Assert b.CapacityB = savedCapB
    '
    'Assign via default member
    s = Bytes(65, 66, 67)
    b = s
    Debug.Assert b.LengthB = 3
    Debug.Assert b.Length = 1
    Debug.Assert b = s
    '
    'Append after Let Value
    b.Append Bytes(68, 69)
    Debug.Assert b.LengthB = 5
    Debug.Assert b.Value = Bytes(65, 66, 67, 68, 69)
    '
    Dim o As Object
    Dim v As Variant
    '
    'Early-bound default member
    b = "Early"
    Debug.Assert b = "Early"
    '
    'Late-bound Object default member
    Set o = b
    Debug.Assert o = "Early"
    o = "LateObj"
    Debug.Assert b = "LateObj"
    o.Append "!"
    Debug.Assert o = "LateObj!"
    '
    'Late-bound Variant default member
    Set v = b
    Debug.Assert v = "LateObj!"
End Sub

Private Sub TestEnsureCapacity()
    Dim b As New StringBuffer
    Dim s As String
    Dim savedCapB As Long
    '
    'No-op
    b.EnsureCapacity MIN_LONG
    b.EnsureCapacity -1
    b.EnsureCapacity 0
    b.EnsureCapacityB MIN_LONG
    b.EnsureCapacityB -1
    b.EnsureCapacityB 0
    Debug.Assert b.Capacity = 0
    Debug.Assert b.CapacityB = 0
    '
    b.EnsureCapacityB 5
    Debug.Assert b.CapacityB >= 5
    Debug.Assert b.Capacity = b.CapacityB \ 2
    savedCapB = b.CapacityB
    '
    b.EnsureCapacityB savedCapB
    b.EnsureCapacity b.Capacity
    Debug.Assert b.CapacityB = savedCapB
    '
    s = Bytes(1, 2, 3)
    b.Append s
    b.EnsureCapacity savedCapB + 8
    Debug.Assert b.Capacity >= savedCapB + 8
    Debug.Assert b.LengthB = 3
    Debug.Assert b.Value = s
End Sub

Private Sub TestInsert()
    Dim b As New StringBuffer
    '
    On Error Resume Next
    b.Insert 2, "CD"
    Debug.Assert Err.Number = subscriptOutOfRangeErr
    On Error GoTo 0
    '
    b.Insert 1, "CD"
    Debug.Assert b.Value = "CD"
    b.Insert 1, "AB"
    Debug.Assert b.Value = "ABCD"
    b.Insert 3, "12"
    Debug.Assert b.Value = "AB12CD"
    b.Insert b.Length, "!"
    Debug.Assert b.Value = "AB12C!D"
    b.Insert b.Length + 1, "EF"
    Debug.Assert b.Value = "AB12C!DEF"
    '
    'No-op
    b.Insert 1, vbNullString
    b.Insert 3, vbNullString
    b.Insert b.Length + 1, vbNullString
    Debug.Assert b.Value = "AB12C!DEF"
    '
    b.Value = "AC"
    b.Insert 2, b.Value
    Debug.Assert b = "AACC"
    '
    b.Reset
    b.Append "ABFGH"
    b.Insert 3, "CDE"
    Debug.Assert b.Value = "ABCDEFGH"
End Sub

Private Sub TestInsertB()
    Dim b As New StringBuffer
    '
    b.InsertB 1, ChrB$(20)
    Debug.Assert b.Value = ChrB$(20)
    Debug.Assert b.LengthB = 1
    '
    b.InsertB 1, ChrB$(10)
    Debug.Assert b.Value = Bytes(10, 20)
    b.InsertB 3, ChrB$(40)
    Debug.Assert b.Value = Bytes(10, 20, 40)
    b.InsertB 3, ChrB$(30)
    Debug.Assert b.Value = Bytes(10, 20, 30, 40)
    b.InsertB 2, Bytes(11, 12, 13)
    Debug.Assert b.Value = Bytes(10, 11, 12, 13, 20, 30, 40)
    Debug.Assert b.LengthB = 7
    Debug.Assert b.Length = 3
    '
    b.InsertB 8, vbNullString
    Debug.Assert b.LengthB = 7
    '
    On Error Resume Next
    b.InsertB 9, vbNullString
    Debug.Assert Err.Number = subscriptOutOfRangeErr
    On Error GoTo 0
End Sub

Private Sub TestDelete()
    Dim b As New StringBuffer
    '
    b.Append "ABCDEFGH"
    b.Delete 1, 0
    Debug.Assert b.Value = "ABCDEFGH"
    '
    b.Delete 6, 2
    Debug.Assert b.Value = "ABCDEH"
    b.Delete 1, 2
    Debug.Assert b.Value = "CDEH"
    b.Delete 3, 100
    Debug.Assert b.Value = "CD"
    '
    b.Delete 1, 2
    Debug.Assert b.Length = 0
    Debug.Assert b.LengthB = 0
    Debug.Assert LenB(b.Value) = 0
End Sub

Private Sub TestDeleteB()
    Dim b As New StringBuffer
    '
    b.Value = Bytes(10, 20, 30, 40, 50, 60, 70)
    b.DeleteB 7, 0
    Debug.Assert b.LengthB = 7
    '
    b.DeleteB 3, 1
    Debug.Assert b.Value = Bytes(10, 20, 40, 50, 60, 70)
    '
    b.DeleteB 1, 3
    Debug.Assert b.Value = Bytes(50, 60, 70)
    Debug.Assert b.LengthB = 3
    '
    b.DeleteB 2, 50
    Debug.Assert b.Value = ChrB$(50)
    Debug.Assert b.LengthB = 1
    '
    b.DeleteB 1, 1
    Debug.Assert b.LengthB = 0
    Debug.Assert LenB(b.Value) = 0
End Sub

Private Sub TestReplace()
    Dim b As New StringBuffer
    '
    'Equal-length replacement
    b.Value = "HGFEDCBA"
    b.Replace 2, 2, "XX"
    Debug.Assert b.Value = "HXXEDCBA"
    '
    'Shorter replacement
    b.Value = "{""a"", ""b"", "
    b.Replace b.Length - 1, 2, "}"
    Debug.Assert b.Value = "{""a"", ""b""}"
    '
    'Shorter replacement in middle
    b.Value = "ABCDEF"
    b.Replace 2, 3, "X"
    Debug.Assert b.Value = "AXEF"
    '
    'Empty replacement - acts as Delete
    b.Replace 2, 2, vbNullString
    Debug.Assert b.Value = "AF"
    '
    'Longer replacement in middle
    b.Replace 2, 1, "12345"
    Debug.Assert b.Value = "A12345"
    b.Replace 2, 2, "XYZ"
    Debug.Assert b.Value = "AXYZ345"
    '
    'Zero-length slice replacement - acts as Insert
    b.Value = "AC"
    b.Replace 2, 0, "B"
    Debug.Assert b.Value = "ABC"
End Sub

Private Sub TestReplaceB()
    Dim b As New StringBuffer
    '
    'UTF-8 style replacement
    b.Value = Bytes(&H50, &H3A, &H20, &H24, &H39)
    b.ReplaceB 4, 1, Bytes(&HE2, &H82, &HAC)
    Debug.Assert b.Value = Bytes(&H50, &H3A, &H20, &HE2, &H82, &HAC, &H39)
    Debug.Assert b.LengthB = 7
    '
    b.ReplaceB 4, 3, Bytes(&H24)
    Debug.Assert b.Value = Bytes(&H50, &H3A, &H20, &H24, &H39)
    Debug.Assert b.LengthB = 5
    '
    'In place
    b.ReplaceB 1, 2, Bytes(&H41, &H42)
    Debug.Assert b.Value = Bytes(&H41, &H42, &H20, &H24, &H39)
    '
    'Delete
    b.ReplaceB 2, 3, vbNullString
    Debug.Assert b.Value = Bytes(&H41, &H39)
    '
    'Insert
    b.ReplaceB 2, 0, Bytes(&H42, &H43, &H44)
    Debug.Assert b.Value = Bytes(&H41, &H42, &H43, &H44, &H39)
End Sub

Private Sub TestOverwrite()
    Dim b As New StringBuffer
    '
    b.Value = "ABCDEF"
    b.Overwrite 2, "XY" 'No length arg passed
    Debug.Assert b.Value = "AXYDEF"
    Debug.Assert b.Length = 6
    '
    b.Overwrite 5, "12345"
    Debug.Assert b.Value = "AXYD12"
    Debug.Assert b.Length = 6
    '
    b.Overwrite 1, "ZZZZZZ", 3 'Left$(..., 3) not needed
    Debug.Assert b.Value = "ZZZD12"
    '
    b.Overwrite 2, "q", 4
    Debug.Assert b.Value = "ZqZD12"
    '
    'No-op
    b.Overwrite 1, "WWW", 0
    b.Overwrite 1, vbNullString
    Debug.Assert b = "ZqZD12"
End Sub

Private Sub TestOverwriteB()
    Dim b As New StringBuffer
    '
    b.Value = Bytes(1, 2, 3, 4, 5)
    b.OverwriteB 2, Bytes(20, 30)
    Debug.Assert b.Value = Bytes(1, 20, 30, 4, 5)
    '
    b.OverwriteB 4, Bytes(40, 50, 60, 70)
    Debug.Assert b.Value = Bytes(1, 20, 30, 40, 50)
    Debug.Assert b.LengthB = 5
    '
    b.OverwriteB 1, Bytes(91, 92, 93, 94), 2
    Debug.Assert b.Value = Bytes(91, 92, 30, 40, 50)
    '
    b.OverwriteB 3, Bytes(77), 3
    Debug.Assert b.Value = Bytes(91, 92, 77, 40, 50)
    '
    'No-op
    b.OverwriteB 5, Bytes(88), 0
    b.OverwriteB 5, vbNullString
    Debug.Assert b.Value = Bytes(91, 92, 77, 40, 50)
End Sub

Private Sub TestSubstitute()
    Dim b As New StringBuffer
    '
    b.Substitute "a", "b"
    Debug.Assert LenB(b.Value) = 0
    '
    b.EnsureCapacity 20 'Unused buffer spaces must not be matched
    b.Value = "abcabc"
    b.Substitute vbNullString, "X"
    b.Substitute "b", "X", maxCount:=0
    b.Substitute "b", "X", startW:=7
    b.Substitute " ", "X"
    b.Substitute "c ", "X"
    b.Substitute "abcdefg", "X"
    Debug.Assert b.Value = "abcabc"
    '
    b.Substitute "b", "B"
    Debug.Assert b.Value = "aBcaBc"
    b.Substitute "Bc", "X"
    Debug.Assert b.Value = "aXaX"
    b.Substitute "X", vbNullString
    Debug.Assert b.Value = "aa"
    b.Substitute "a", "12345"
    Debug.Assert b.Value = "1234512345"
    '
    b.Value = "aaaa"
    b.Substitute "aa", "aaa"
    Debug.Assert b.Value = "aaaaaa"
    b.Substitute "aa", "a"
    Debug.Assert b.Value = "aaa"
    '
    b.Value = "abcabc"
    b.Substitute "b", "X", startW:=3
    Debug.Assert b.Value = "abcaXc"
    '
    b.Value = "a-b-c-d"
    b.Substitute "-", "+", maxCount:=2
    Debug.Assert b.Value = "a+b+c-d"
    b.Value = "a-b-c-d"
    b.Substitute "-", "+", startW:=3, maxCount:=1
    Debug.Assert b.Value = "a-b+c-d"
    '
    b.Value = "Abc ABC abc"
    b.Substitute "abc", "XY", startW:=2, maxCount:=1, compMode:=vbTextCompare
    Debug.Assert b.Value = "Abc XY abc"
    b.Substitute "ABC", "!", compMode:=vbTextCompare
    Debug.Assert b.Value = "! XY !"
    '
    Dim oddTail As String: oddTail = ChrB$(&H5A)
    b.Value = "abca" & oddTail
    b.Substitute "a", "XYZ"
    Debug.Assert b.Value = "XYZbcXYZ" & oddTail
    '
    'Large slice (> 8192 wide chars -> exercises SubstituteBytes wide path)
    Const bigN As Long = 20000
    Dim bigS As String: bigS = String$(bigN, "a")
    b.Value = bigS & oddTail
    b.Substitute ChrB$(0) & ChrB$(AscB("a")), "X"
    Debug.Assert b.Value = bigS & oddTail
    b.Substitute "a", "b"
    Debug.Assert b.Value = String$(bigN, "b") & oddTail
    b.Substitute "bb", "xyz"
    Debug.Assert b.Length = (bigN \ 2) * 3
    Debug.Assert Len(b) = b.Length
    Debug.Assert LenB(b) = b.Length * 2 + 1
    b.Substitute "xyz", "c"
    Debug.Assert b.Value = String$(bigN \ 2, "c") & oddTail
    b.Substitute "c", vbNullString
    Debug.Assert b.Value = oddTail
    '
    On Error Resume Next
    b.Substitute "x", "y", startW:=0
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.Substitute "x", "y", startW:=MIN_LONG
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.Substitute "x", "y", maxCount:=-2
    Debug.Assert Err.Number = invalidCallErr: Err.Clear
    b.Substitute "x", "y", maxCount:=MIN_LONG
    Debug.Assert Err.Number = invalidCallErr: Err.Clear
    On Error GoTo 0
End Sub

Private Sub TestSubstituteB()
    Dim b As New StringBuffer
    '
    b.SubstituteB ChrB$(1), ChrB$(2)
    Debug.Assert LenB(b.Value) = 0
    '
    b.EnsureCapacityB 40
    b.Value = Bytes(10, 20, 30, 20, 10)
    b.SubstituteB vbNullString, ChrB$(99)
    b.SubstituteB ChrB$(20), ChrB$(99), maxCount:=0
    b.SubstituteB ChrB$(20), ChrB$(99), startB:=6
    b.SubstituteB ChrB$(&H20), ChrB$(99)
    b.SubstituteB ChrB$(0), ChrB$(99)
    b.SubstituteB Bytes(10, &H20), ChrB$(99)
    b.SubstituteB Bytes(1, 2, 3, 4, 5, 6), ChrB$(99)
    Debug.Assert b.Value = Bytes(10, 20, 30, 20, 10)
    '
    b.SubstituteB ChrB$(20), ChrB$(25)
    Debug.Assert b.Value = Bytes(10, 25, 30, 25, 10)
    '
    Dim s As String: s = Bytes(&HE2, &H82, &HAC)
    Dim d As String: d = ChrB$(&H24)
    '
    b.Value = s & Bytes(&H20) & s & s
    b.SubstituteB s, d
    Debug.Assert b.Value = Bytes(&H24, &H20, &H24, &H24)
    '
    b.Value = Bytes(9, 1, 9, 9, 2, 9)
    b.SubstituteB ChrB$(9), vbNullString
    Debug.Assert b.Value = Bytes(1, 2)
    b.SubstituteB Bytes(1, 2), vbNullString
    Debug.Assert LenB(b.Value) = 0
    '
    Dim i As Long
    '
    b.Reset
    For i = 1 To 25
        b.Append d
        b.Append ChrB$(i)
    Next i
    b.Append d
    b.SubstituteB d, s
    Debug.Assert b.LengthB = 26 * 3 + 25
    Debug.Assert b.SubstringB(1, 3) = s
    Debug.Assert b.SubstringB(b.LengthB - 2, 3) = s
    '
    b.Value = Bytes(7, 7, 7, 7)
    b.SubstituteB Bytes(7, 7), Bytes(7, 7, 7)
    Debug.Assert b.Value = Bytes(7, 7, 7, 7, 7, 7)
    b.SubstituteB Bytes(7, 7), ChrB$(7)
    Debug.Assert b.Value = Bytes(7, 7, 7)
    '
    b.Value = Bytes(1, 2, 1, 2, 1, 2, 1)
    b.SubstituteB ChrB$(1), ChrB$(9), startB:=2, maxCount:=2
    Debug.Assert b.Value = Bytes(1, 2, 9, 2, 9, 2, 1)
    '
    b.Value = Bytes(0, 5, 0, 0, 5)
    b.SubstituteB ChrB$(0), Bytes(8, 9)
    Debug.Assert b.Value = Bytes(8, 9, 5, 8, 9, 8, 9, 5)
    '
    On Error Resume Next
    b.SubstituteB ChrB$(1), ChrB$(2), startB:=0
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.SubstituteB ChrB$(1), ChrB$(2), startB:=MIN_LONG
    Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    b.SubstituteB ChrB$(1), ChrB$(2), maxCount:=-2
    Debug.Assert Err.Number = invalidCallErr: Err.Clear
    b.SubstituteB ChrB$(1), ChrB$(2), maxCount:=MIN_LONG
    Debug.Assert Err.Number = invalidCallErr: Err.Clear
    On Error GoTo 0
End Sub

Private Sub TestSubstring()
    Dim b As New StringBuffer
    b.Value = "ABCDEF"
    '
    Debug.Assert LenB(b.Substring(1, 0)) = 0
    Debug.Assert b.Substring(2, 3) = "BCD"
    Debug.Assert b.Substring(1, 1) = "A"
    Debug.Assert b.Substring(6, 1) = "F"
    Debug.Assert b.Substring(4, 99) = "DEF"
    Debug.Assert b.Substring(1, 6) = "ABCDEF"
    Debug.Assert b.Substring(3) = "CDEF"
End Sub

Private Sub TestSubstringB()
    Dim b As New StringBuffer
    b.Value = Bytes(11, 22, 33, 44, 55)
    '
    Debug.Assert LenB(b.SubstringB(1, 0)) = 0
    Debug.Assert b.SubstringB(1, 1) = Bytes(11)
    Debug.Assert b.SubstringB(2, 3) = Bytes(22, 33, 44)
    Debug.Assert b.SubstringB(5, 1) = Bytes(55)
    Debug.Assert b.SubstringB(3, 99) = Bytes(33, 44, 55)
    Debug.Assert b.SubstringB(3) = Bytes(33, 44, 55)
End Sub

Private Sub TestReverse()
    Dim b As New StringBuffer
    '
    b.Reverse
    Debug.Assert LenB(b.Value) = 0
    b.Value = "A"
    b.Reverse
    Debug.Assert b.Value = "A"
    '
    b.Value = "AB"
    b.Reverse
    Debug.Assert b.Value = "BA"
    '
    b.Value = "ABCDEFGH"
    b.Reverse
    Debug.Assert b.Value = "HGFEDCBA"
    b.Reverse
    Debug.Assert b.Value = "ABCDEFGH"
    '
    Dim oddBytes As String: oddBytes = Bytes(1, 2, 3, 4, 5)
    b.Value = oddBytes
    On Error Resume Next
    b.Reverse
    Debug.Assert Err.Number = invalidCallErr
    On Error GoTo 0
    '
    Debug.Assert b.Value = oddBytes
    b.Reverse failIfOddByte:=False
    Debug.Assert b = Bytes(3, 4, 1, 2)
End Sub

Private Sub TestReverseB()
    Dim b As New StringBuffer
    Dim i As Long
    '
    b.ReverseB
    Debug.Assert LenB(b.Value) = 0
    b.Value = Bytes(1)
    b.ReverseB
    Debug.Assert b.Value = Bytes(1)
    b.Value = Bytes(1, 2)
    b.ReverseB
    Debug.Assert b.Value = Bytes(2, 1)
    b.Value = Bytes(1, 2, 3)
    b.ReverseB
    Debug.Assert b.Value = Bytes(3, 2, 1)
    b.Value = Bytes(1, 2, 3, 4)
    b.ReverseB
    Debug.Assert b.Value = Bytes(4, 3, 2, 1)
    b.Value = Bytes(1, 2, 3, 4, 5)
    b.ReverseB
    Debug.Assert b.Value = Bytes(5, 4, 3, 2, 1)
    '
    Dim fwd() As Byte: ReDim fwd(0 To 255)
    Dim rev() As Byte: ReDim rev(0 To 255)
    For i = 0 To 255
        fwd(i) = CByte(i)
        rev(255 - i) = fwd(i)
    Next i
    Dim fwdStr As String: fwdStr = fwd
    Dim revStr As String: revStr = rev
    b.Value = fwdStr
    b.ReverseB
    Debug.Assert b.Value = revStr
    b.ReverseB
    Debug.Assert b.Value = fwdStr
End Sub

Private Sub TestReset()
    Dim b As New StringBuffer
    '
    b.Append "Some text to allocate capacity"
    Debug.Assert b.Length > 0
    Debug.Assert b.Capacity > 0
    '
    b.Reset
    Debug.Assert b.Length = 0
    Debug.Assert b.LengthB = 0
    Debug.Assert b.Capacity = 0
    Debug.Assert b.CapacityB = 0
    Debug.Assert LenB(b.Value) = 0
    '
    b.Append Bytes(97, 98, 99)
    Debug.Assert b.LengthB = 3
    Debug.Assert b.Value = Bytes(97, 98, 99)
End Sub

Private Sub TestOddBytes()
    Dim b As New StringBuffer
    Dim c As String: c = ChrB$(&H5A) 'Z
    '
    b.Append "abc"
    b.Append c
    Debug.Assert b.LengthB = 7
    Debug.Assert b.Length = 3
    '
    Debug.Assert b.Substring(2, MAX_LONG) = "bc"
    Debug.Assert b.SubstringB(3, MAX_LONG) = "bc" & c
    '
    b.Overwrite 2, "XY"
    Debug.Assert b.Value = "aXY" & c
    '
    b.Replace 2, 2, "123"
    Debug.Assert b.Value = "a123" & c
    '
    b.Insert 5, "!"
    Debug.Assert b.Value = "a123!" & c
    '
    b.Delete 2, MAX_LONG
    Debug.Assert b.Value = "a"
    Debug.Assert b.LengthB = 2
    Debug.Assert b.Length = 1
End Sub

Private Sub TestUTF8()
    Dim b As New StringBuffer
    '
    Dim ch1 As String: ch1 = Bytes(&H41)
    Dim ch2 As String: ch2 = Bytes(&HC3, &HA9)
    Dim ch3 As String: ch3 = Bytes(&HE2, &H82, &HAC)
    Dim ch4 As String: ch4 = Bytes(&HF0, &H9D, &H84, &H9E)
    '
    b.Append ch1
    Debug.Assert b.LengthB = 1
    b.Append ch2
    Debug.Assert b.LengthB = 3
    b.Append ch3
    Debug.Assert b.LengthB = 6
    b.Append ch4
    Debug.Assert b.LengthB = 10
    Debug.Assert b.Value = ch1 & ch2 & ch3 & ch4
    '
    Debug.Assert b.SubstringB(1, 1) = ch1
    Debug.Assert b.SubstringB(2, 2) = ch2
    Debug.Assert b.SubstringB(4, 3) = ch3
    Debug.Assert b.SubstringB(7, 4) = ch4
    '
    b.DeleteB 2, 2
    Debug.Assert b.LengthB = 8
    Debug.Assert b.Value = ch1 & ch3 & ch4
    '
    b.InsertB 2, ch2
    Debug.Assert b.LengthB = 10
    Debug.Assert b.Value = ch1 & ch2 & ch3 & ch4
End Sub

Private Sub TestOverflow()
    Dim b As New StringBuffer
    Dim v As Variant
    Dim l As Long
    '
    For Each v In Array(0, 1, 2, 3, &H3FFFFFFF, &H40000000, 2147483645, 2147483646, MAX_LONG)
        l = CLng(v)
        '
        b.Value = "abc"
        b.Delete 2, l
        If l = 0 Then
            Debug.Assert b.Value = "abc"
        ElseIf l = 1 Then
            Debug.Assert b.Value = "ac"
        Else
            Debug.Assert b.Value = "a"
        End If
        '
        b.Value = Bytes(97, 98, 99)
        b.DeleteB 2, l
        If l = 0 Then
            Debug.Assert b.Value = Bytes(97, 98, 99)
        ElseIf l = 1 Then
            Debug.Assert b.Value = Bytes(97, 99)
        Else
            Debug.Assert b.Value = Bytes(97)
        End If
        '
        b.Value = "abc"
        b.Replace 2, l, "XY"
        If l = 0 Then
            Debug.Assert b.Value = "aXYbc"
        ElseIf l = 1 Then
            Debug.Assert b.Value = "aXYc"
        Else
            Debug.Assert b.Value = "aXY"
        End If
        '
        b.Value = Bytes(97, 98, 99)
        b.ReplaceB 2, l, Bytes(88, 89)
        If l = 0 Then
            Debug.Assert b.Value = Bytes(97, 88, 89, 98, 99)
        ElseIf l = 1 Then
            Debug.Assert b.Value = Bytes(97, 88, 89, 99)
        Else
            Debug.Assert b.Value = Bytes(97, 88, 89)
        End If
        '
        b.Value = "abc"
        b.Overwrite 2, "XY", l
        If l = 0 Then
            Debug.Assert b.Value = "abc"
        ElseIf l = 1 Then
            Debug.Assert b.Value = "aXc"
        Else
            Debug.Assert b.Value = "aXY"
        End If
        '
        b.Value = Bytes(97, 98, 99)
        b.OverwriteB 2, Bytes(88, 89), l
        If l = 0 Then
            Debug.Assert b.Value = Bytes(97, 98, 99)
        ElseIf l = 1 Then
            Debug.Assert b.Value = Bytes(97, 88, 99)
        Else
            Debug.Assert b.Value = Bytes(97, 88, 89)
        End If
    Next v
    '
    Dim prevCap As Long
    Dim prevCapB As Long
    '
    For Each v In Array(&H40000000, MAX_LONG - 1, MAX_LONG)
        Set b = New StringBuffer
        b.Append "abc"
        prevCap = b.Capacity
        prevCapB = b.CapacityB
        '
        On Error Resume Next
        b.EnsureCapacity CLng(v)
        Debug.Assert Err.Number = outOfStringSpaceErr
        On Error GoTo 0
        '
        Debug.Assert b.Capacity = prevCap
        Debug.Assert b.CapacityB = prevCapB
        Debug.Assert b.Length = 3
        Debug.Assert b.Value = "abc"
        '
        b.Append "0123456789"
        Debug.Assert b.Length = 13
        Debug.Assert b.Value = "abc0123456789"
    Next v
End Sub

Private Sub TestBoundary()
    Dim b As New StringBuffer
    Dim v As Variant
    '
    b.Value = "abc"
    '
    On Error Resume Next
    For Each v In Array(MIN_LONG, -100, -1, 0, 4, 100, MAX_LONG)
        b.Delete CLng(v), 1
        If v < 1 Then
            Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        Else 'No-op
            Debug.Assert Err.Number = 0
        End If
        b.Replace CLng(v), 1, "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        b.Overwrite CLng(v), "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        If v < 1 Then
            b.Substring CLng(v), 1
            Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        Else 'No-op
            Debug.Assert LenB(b.Substring(CLng(v), 1)) = 0
        End If
    Next v
    For Each v In Array(MIN_LONG, -100, -1, 0, 7, 100, MAX_LONG)
        b.DeleteB CLng(v), 1
        If v < 1 Then
            Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        Else 'No-op
            Debug.Assert Err.Number = 0
        End If
        b.ReplaceB CLng(v), 1, "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        b.OverwriteB CLng(v), "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        If v < 1 Then
            b.SubstringB CLng(v), 1
            Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
        Else 'No-op
            Debug.Assert LenB(b.SubstringB(CLng(v), 1)) = 0
        End If
    Next v
    For Each v In Array(MIN_LONG, -1, 0, 5, MAX_LONG)
        b.Insert CLng(v), "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    Next v
    For Each v In Array(MIN_LONG, -1, 0, 8, MAX_LONG)
        b.InsertB CLng(v), "x"
        Debug.Assert Err.Number = subscriptOutOfRangeErr: Err.Clear
    Next v
    On Error GoTo 0
    '
    Debug.Assert b.Value = "abc"
    Debug.Assert b.Length = 3
    Debug.Assert b.LengthB = 6
End Sub

'Check mixed operations against native string operations
Private Sub TestMixed()
    Dim b As New StringBuffer
    Dim w As New StringBuffer
    Dim nativeB As String
    Dim nativeW As String
    Dim seed As Long: seed = 123456789
    Dim i As Long
    Dim op As Long
    Dim posB As Long
    Dim posW As Long
    Dim countB As Long
    Dim countW As Long
    Dim maxCountB As Long
    Dim maxCountW As Long
    Dim chunkB As String
    Dim chunkW As String
    Dim nLenB As Long
    Dim nLenW As Long
    '
    For i = 1 To 1000
        nLenB = LenB(nativeB)
        nLenW = Len(nativeW)
        op = NextRand(seed) Mod 8
        chunkB = RandomStringB(seed, NextRand(seed) Mod 15)
        chunkW = RandomStringW(seed, NextRand(seed) Mod 12)
        '
        Select Case op
        Case 0 'Append
            b.Append chunkB
            w.Append chunkW
            '
            nativeB = nativeB & chunkB
            nativeW = nativeW & chunkW
        Case 1 'Insert / InsertB
            posB = (NextRand(seed) Mod (nLenB + 1)) + 1
            posW = (NextRand(seed) Mod (nLenW + 1)) + 1
            '
            b.InsertB posB, chunkB
            w.Insert posW, chunkW
            '
            nativeB = LeftB$(nativeB, posB - 1) & chunkB & MidB$(nativeB, posB)
            nativeW = Left$(nativeW, posW - 1) & chunkW & Mid$(nativeW, posW)
        Case 2 'Delete / DeleteB
            If nLenB * nLenW > 0 Then
                posB = (NextRand(seed) Mod nLenB) + 1
                posW = (NextRand(seed) Mod nLenW) + 1
                '
                countB = NextRand(seed) Mod (nLenB + 3)
                countW = NextRand(seed) Mod (nLenW + 3)
                '
                b.DeleteB posB, countB
                w.Delete posW, countW
                '
                If countB >= nLenB - posB + 1 Then
                    nativeB = LeftB$(nativeB, posB - 1)
                Else
                    nativeB = LeftB$(nativeB, posB - 1) & MidB$(nativeB, posB + countB)
                End If
                If countW >= nLenW - posW + 1 Then
                    nativeW = Left$(nativeW, posW - 1)
                Else
                    nativeW = Left$(nativeW, posW - 1) & Mid$(nativeW, posW + countW)
                End If
            End If
        Case 3 'Replace / ReplaceB
            If nLenB * nLenW > 0 Then
                posB = (NextRand(seed) Mod nLenB) + 1
                posW = (NextRand(seed) Mod nLenW) + 1
                '
                countB = NextRand(seed) Mod (nLenB + 3)
                countW = NextRand(seed) Mod (nLenW + 3)
                '
                b.ReplaceB posB, countB, chunkB
                w.Replace posW, countW, chunkW
                '
                If countB >= nLenB - posB + 1 Then
                    nativeB = LeftB$(nativeB, posB - 1) & chunkB
                Else
                    nativeB = LeftB$(nativeB, posB - 1) & chunkB & MidB$(nativeB, posB + countB)
                End If
                If countW >= nLenW - posW + 1 Then
                    nativeW = Left$(nativeW, posW - 1) & chunkW
                Else
                    nativeW = Left$(nativeW, posW - 1) & chunkW & Mid$(nativeW, posW + countW)
                End If
            End If
        Case 4 'Overwrite / OverwriteB
            If nLenB * nLenW > 0 Then
                posB = (NextRand(seed) Mod nLenB) + 1
                posW = (NextRand(seed) Mod nLenW) + 1
                '
                If (NextRand(seed) Mod 2) = 0 Then
                    b.OverwriteB posB, chunkB
                    w.Overwrite posW, chunkW
                    '
                    maxCountB = nLenB - posB + 1
                    maxCountW = nLenW - posW + 1
                Else
                    countB = NextRand(seed) Mod (nLenB + 3)
                    countW = NextRand(seed) Mod (nLenW + 3)
                    '
                    b.OverwriteB posB, chunkB, countB
                    w.Overwrite posW, chunkW, countW
                    '
                    maxCountB = nLenB - posB + 1
                    maxCountW = nLenW - posW + 1
                    '
                    If countB < maxCountB Then maxCountB = countB
                    If countW < maxCountW Then maxCountW = countW
                End If
                If maxCountB > 0 And LenB(chunkB) > 0 Then
                    MidB$(nativeB, posB, maxCountB) = chunkB
                End If
                If maxCountW > 0 And Len(chunkW) > 0 Then
                    Mid$(nativeW, posW, maxCountW) = chunkW
                End If
            End If
        Case 5 'Reverse / ReverseB
            b.ReverseB
            w.Reverse
            '
            nativeB = ReverseB(nativeB)
            nativeW = StrReverse(nativeW)
        Case 6 'SubstringB check
            If nLenB * nLenW > 0 Then
                posB = (NextRand(seed) Mod nLenB) + 1
                posW = (NextRand(seed) Mod nLenW) + 1
                '
                countB = NextRand(seed) Mod (nLenB + 3)
                countW = NextRand(seed) Mod (nLenW + 3)
                '
                maxCountB = nLenB - posB + 1
                maxCountW = nLenW - posW + 1
                '
                If countB < maxCountB Then maxCountB = countB
                If countW < maxCountW Then maxCountW = countW
                '
                Debug.Assert b.SubstringB(posB, countB) = MidB$(nativeB, posB, maxCountB)
                Debug.Assert w.Substring(posW, countW) = Mid$(nativeW, posW, maxCountW)
            End If
        Case 7 'Reset / Value (Let)
            If (NextRand(seed) Mod 10) = 0 Then
                If (NextRand(seed) Mod 2) = 0 Then
                    b.Reset
                    w.Reset
                    '
                    nativeB = vbNullString
                    nativeW = vbNullString
                Else
                    b.Value = chunkB
                    w.Value = chunkW
                    '
                    nativeB = chunkB
                    nativeW = chunkW
                End If
            End If
        End Select
        '
        Debug.Assert b.LengthB = LenB(nativeB)
        Debug.Assert w.LengthB = LenB(nativeW)
        Debug.Assert b.Length = Len(nativeB)
        Debug.Assert w.Length = Len(nativeW)
        Debug.Assert b.Value = nativeB
        Debug.Assert w.Value = nativeW
    Next i
End Sub

'*******************************************************************************
'Utilities
'*******************************************************************************
Private Function Bytes(ParamArray values() As Variant) As String
    Dim ub As Long: ub = UBound(values)
    If ub < 0 Then Exit Function
    '
    Dim b() As Byte: ReDim b(0 To ub)
    Dim i As Long
    For i = 0 To ub
        b(i) = values(i)
    Next i
    Bytes = b
End Function
Private Function NextRand(ByRef seed As Long) As Long
    Const modulus As Long = &H7FFFFFFF
    Dim nextVal As Double
    nextVal = CDbl(seed) * 48271#
    seed = CLng(nextVal - Fix(nextVal / CDbl(modulus)) * CDbl(modulus))
    If seed <= 0 Then seed = seed + modulus - 1
    NextRand = seed
End Function
Private Function RandomStringB(ByRef seed As Long, ByVal byteCount As Long) As String
    If byteCount <= 0 Then Exit Function
    Dim b() As Byte: ReDim b(0 To byteCount - 1)
    Dim i As Long
    For i = 0 To byteCount - 1
        b(i) = CByte(NextRand(seed) And &HFF&)
    Next i
    RandomStringB = b
End Function
Private Function RandomStringW(ByRef seed As Long, ByVal charCount As Long) As String
    If charCount <= 0 Then Exit Function
    Dim s As String: s = Space$(charCount)
    Dim i As Long
    For i = 1 To charCount
        Mid$(s, i) = ChrW$(NextRand(seed) And &H7FFF&)
    Next i
    RandomStringW = s
End Function
Private Function ReverseB(ByRef s As String) As String
    Dim n As Long: n = LenB(s)
    If n <= 1 Then
        ReverseB = s
        Exit Function
    End If
    Dim src() As Byte: src = s
    Dim dst() As Byte: ReDim dst(0 To n - 1)
    Dim i As Long
    For i = 0 To n - 1
        dst(i) = src(n - 1 - i)
    Next i
    ReverseB = dst
End Function
