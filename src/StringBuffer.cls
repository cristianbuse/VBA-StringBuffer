VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StringBuffer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'''=============================================================================
''' VBA StringBuffer
''' ------------------------------------------------
''' https://github.com/cristianbuse/VBA-StringBuffer
''' ------------------------------------------------
''' MIT License
'''
''' Copyright (c) 2019 Ion Cristian Buse
'''
''' Permission is hereby granted, free of charge, to any person obtaining a copy
''' of this software and associated documentation files (the "Software"), to
''' deal in the Software without restriction, including without limitation the
''' rights to use, copy, modify, merge, publish, distribute, sublicense, and/or
''' sell copies of the Software, and to permit persons to whom the Software is
''' furnished to do so, subject to the following conditions:
'''
''' The above copyright notice and this permission notice shall be included in
''' all copies or substantial portions of the Software.
'''
''' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
''' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
''' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
''' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
''' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
''' FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS
''' IN THE SOFTWARE.
'''=============================================================================

''==============================================================================
'' Description:
''    * Fast string buffer supporting both wide characters (2 bytes each, e.g.
''      UTF-16) and 1-byte / multi-byte sequences (e.g. ASCII, ANSI, UTF-8),
''      including strings with an odd number of bytes
''    * Uses the 'MidB$' statement internally for high-speed in-place writes
''    * Mac and Windows compatible (pure native VBA, no API declarations)
'' Methods:
''    * Append
''         - Append text (1-byte or 2-byte characters) to the end of the buffer
''    * Delete / DeleteB
''         - Delete a portion of the buffer by character or byte position
''    * EnsureCapacity / EnsureCapacityB
''         - Pre-allocate buffer capacity in wide characters or bytes
''    * Insert / InsertB
''         - Insert text at a given character or byte position
''    * Overwrite / OverwriteB
''         - Overwrite existing characters or bytes in-place without shifting
''    * Replace / ReplaceB
''         - Replace a slice of characters or bytes, resizing/shifting as needed
''    * Reset
''         - Clear the buffer and release allocated string memory
''    * Reverse / ReverseB
''         - Reverse wide characters (2-byte units) or individual bytes
''    * Substitute / SubstituteB
''         - Substitute occurrences of a substring by character or byte match
''    * Substring / SubstringB
''         - Return a substring by character or byte position and length / size
'' Properties:
''    * Capacity / CapacityB <Get>
''         - Return total allocated buffer capacity in wide characters or bytes
''    * Length / LengthB <Get>
''         - Return used length in wide characters or bytes
''    * Value <Get/Let>
''         - Default class member (can be omitted)
''         - Return or assign the used string content
''==============================================================================

Option Explicit

Private Const MAX_CAPACITY_B As Long = &H7FFFFFFF '2,147,483,647 bytes
Private Const HIGH_BIT As Long = &H40000000

Private m_buffer As String
Private m_sizeB As Long
Private m_capacityB As Long

'*******************************************************************************
'Append text (wide or byte characters)
'*******************************************************************************
Public Sub Append(ByRef textToAppend As String)
    Dim addedLenB As Long: addedLenB = LenB(textToAppend)
    '
    If addedLenB = 0 Then Exit Sub
    If addedLenB > m_capacityB - m_sizeB Then
        If addedLenB > MAX_CAPACITY_B - m_sizeB Then
            Err.Raise 14, TypeName(Me) & ".Append", "Out of string space"
        End If
        EnsureCapacityB m_sizeB + addedLenB
    End If
    '
    MidB$(m_buffer, m_sizeB + 1) = textToAppend
    m_sizeB = m_sizeB + addedLenB
End Sub

'*******************************************************************************
'Delete a portion of wide characters
'*******************************************************************************
Public Sub Delete(ByVal startW As Long, ByVal sizeW As Long)
    If startW < 1 Then
        Err.Raise 9, TypeName(Me) & ".Delete", "Invalid Start Index"
    ElseIf sizeW < 0 Then
        Err.Raise 5, TypeName(Me) & ".Delete", "Invalid Length / Size"
    ElseIf (startW > m_sizeB \ 2) Or (sizeW = 0) Then
        Exit Sub
    ElseIf sizeW And HIGH_BIT Then
        m_sizeB = (startW - 1) * 2
    Else
        DeleteB (startW - 1) * 2 + 1, sizeW * 2
    End If
End Sub

'*******************************************************************************
'Delete a portion of bytes
'*******************************************************************************
Public Sub DeleteB(ByVal startB As Long, ByVal sizeB As Long)
    If startB < 1 Then
        Err.Raise 9, TypeName(Me) & ".DeleteB", "Invalid Start Index"
    ElseIf sizeB < 0 Then
        Err.Raise 5, TypeName(Me) & ".DeleteB", "Invalid Length / Size"
    ElseIf sizeB = 0 Or startB > m_sizeB Then
        Exit Sub
    End If
    '
    Dim tailB As Long: tailB = m_sizeB - startB - sizeB + 1
    If tailB <= 0 Then
        m_sizeB = startB - 1
        Exit Sub
    End If
    '
    MidB$(m_buffer, startB) = MidB$(m_buffer, startB + sizeB, tailB)
    m_sizeB = m_sizeB - sizeB
End Sub

'*******************************************************************************
'Extend buffer capacity in wide characters if needed
'*******************************************************************************
Public Sub EnsureCapacity(ByVal minimumCapacityW As Long)
    Const maxCapacityW As Long = &H3FFFFFFF '1,073,741,823 wide chars
    '
    If minimumCapacityW > maxCapacityW Then
        Err.Raise 14, TypeName(Me) & ".EnsureCapacity", "Out of string space"
    ElseIf minimumCapacityW > m_capacityB \ 2 Then
        EnsureCapacityB minimumCapacityW * 2
    End If
End Sub

'*******************************************************************************
'Extend buffer capacity in bytes if needed
'*******************************************************************************
Public Sub EnsureCapacityB(ByVal minimumCapacityB As Long)
    If minimumCapacityB <= m_capacityB Then Exit Sub
    If minimumCapacityB And HIGH_BIT Then
        m_buffer = m_buffer & Space$((MAX_CAPACITY_B - m_capacityB) \ 2) & ChrB$(0)
        m_capacityB = MAX_CAPACITY_B
        Exit Sub
    End If
    '
    Dim newCapacityB As Long: newCapacityB = minimumCapacityB * 2
    '
    m_buffer = m_buffer & Space$((newCapacityB - m_capacityB) \ 2)
    m_capacityB = newCapacityB
End Sub

'*******************************************************************************
'Insert text at 2-byte index
'*******************************************************************************
Public Sub Insert(ByVal startW As Long, ByRef textToInsert As String)
    If (startW < 1) Or (startW > m_sizeB \ 2 + 1) Then
        Err.Raise 9, TypeName(Me) & ".Insert", "Invalid Start Index"
    End If
    InsertB (startW - 1) * 2 + 1, textToInsert
End Sub

'*******************************************************************************
'Insert text at byte index
'*******************************************************************************
Public Sub InsertB(ByVal startB As Long, ByRef textToInsert As String)
    If startB < 1 Then
        Err.Raise 9, TypeName(Me) & ".InsertB", "Invalid Start Index"
    ElseIf startB - 1 > m_sizeB Then
        Err.Raise 9, TypeName(Me) & ".InsertB", "Invalid Start Index"
    End If
    '
    Dim addedLenB As Long: addedLenB = LenB(textToInsert)
    '
    If addedLenB = 0 Then Exit Sub
    If addedLenB > m_capacityB - m_sizeB Then
        If addedLenB > MAX_CAPACITY_B - m_sizeB Then
            Err.Raise 14, TypeName(Me) & ".InsertB", "Out of string space"
        End If
        EnsureCapacityB m_sizeB + addedLenB
    End If
    '
    Dim shiftLenB As Long: shiftLenB = m_sizeB - startB + 1
    '
    If shiftLenB > 0 Then
        MidB$(m_buffer, startB + addedLenB) = MidB$(m_buffer, startB, shiftLenB)
    End If
    MidB$(m_buffer, startB) = textToInsert
    m_sizeB = m_sizeB + addedLenB
End Sub

'*******************************************************************************
'Overwrite wide characters in-place without shifting
'*******************************************************************************
Public Sub Overwrite(ByVal startW As Long _
                   , ByRef overwriteText As String _
                   , Optional ByVal sizeW As Long = &H7FFFFFFF)
    If startW < 1 Or startW > m_sizeB \ 2 Then
        Err.Raise 9, TypeName(Me) & ".Overwrite", "Invalid Start Index"
    ElseIf sizeW < 0 Then
        Err.Raise 5, TypeName(Me) & ".Overwrite", "Invalid Length / Size"
    ElseIf sizeW And HIGH_BIT Then
        OverwriteB (startW - 1) * 2 + 1, overwriteText, MAX_CAPACITY_B
    Else
        OverwriteB (startW - 1) * 2 + 1, overwriteText, sizeW * 2
    End If
End Sub

'*******************************************************************************
'Overwrite bytes in-place without shifting
'*******************************************************************************
Public Sub OverwriteB(ByVal startB As Long _
                    , ByRef overwriteText As String _
                    , Optional ByVal sizeB As Long = &H7FFFFFFF)
    If startB < 1 Or startB > m_sizeB Then
        Err.Raise 9, TypeName(Me) & ".OverwriteB", "Invalid Start Index"
    ElseIf sizeB < 0 Then
        Err.Raise 5, TypeName(Me) & ".OverwriteB", "Invalid Length / Size"
    ElseIf (sizeB = 0) Or (LenB(overwriteText) = 0) Then
        Exit Sub
    End If
    '
    Dim maxSizeB As Long: maxSizeB = m_sizeB - startB + 1
    '
    If sizeB > maxSizeB Then sizeB = maxSizeB
    MidB$(m_buffer, startB, sizeB) = overwriteText
End Sub

'*******************************************************************************
'Replace a slice of wide characters, resizing as needed
'*******************************************************************************
Public Sub Replace(ByVal startW As Long _
                 , ByVal sizeW As Long _
                 , ByRef replacementText As String)
    If startW < 1 Or startW > m_sizeB \ 2 Then
        Err.Raise 9, TypeName(Me) & ".Replace", "Invalid Start Index"
    ElseIf sizeW < 0 Then
        Err.Raise 5, TypeName(Me) & ".Replace", "Invalid Length / Size"
    ElseIf sizeW And HIGH_BIT Then
        ReplaceB (startW - 1) * 2 + 1, MAX_CAPACITY_B, replacementText
    Else
        ReplaceB (startW - 1) * 2 + 1, sizeW * 2, replacementText
    End If
End Sub

'*******************************************************************************
'Replace a slice of bytes, resizing as needed
'*******************************************************************************
Public Sub ReplaceB(ByVal startB As Long _
                  , ByVal sizeB As Long _
                  , ByRef replacementText As String)
    If startB < 1 Or startB > m_sizeB Then
        Err.Raise 9, TypeName(Me) & ".ReplaceB", "Invalid Start Index"
    ElseIf sizeB < 0 Then
        Err.Raise 5, TypeName(Me) & ".ReplaceB", "Invalid Length / Size"
    End If
    '
    Dim maxSizeB As Long: maxSizeB = m_sizeB - startB + 1
    If sizeB > maxSizeB Then sizeB = maxSizeB
    '
    Dim rLenB As Long: rLenB = LenB(replacementText)
    Dim diffB As Long: diffB = rLenB - sizeB
    '
    If diffB > 0 Then
        If diffB > m_capacityB - m_sizeB Then
            If diffB > MAX_CAPACITY_B - m_sizeB Then
                Err.Raise 14, TypeName(Me) & ".ReplaceB", "Out of string space"
            End If
            EnsureCapacityB m_sizeB + diffB
        End If
    End If
    If diffB <> 0 Then
        Dim tailB As Long: tailB = maxSizeB - sizeB
        If tailB > 0 Then
            MidB$(m_buffer, startB + rLenB) = MidB$(m_buffer, startB + sizeB, tailB)
        End If
    End If
    If rLenB > 0 Then
        MidB$(m_buffer, startB) = replacementText
    End If
    m_sizeB = m_sizeB + diffB
End Sub

'*******************************************************************************
'Reset buffer members and release allocated memory
'*******************************************************************************
Public Sub Reset()
    m_buffer = vbNullString
    m_sizeB = 0
    m_capacityB = 0
End Sub

'*******************************************************************************
'Reverse wide characters in-place
'*******************************************************************************
Public Sub Reverse(Optional ByVal failIfOddByte As Boolean = True)
    If failIfOddByte And (m_sizeB Mod 2 = 1) Then
        Err.Raise 5, TypeName(Me) & ".Reverse", "Odd byte length. Use ReverseB"
    End If
    Value = StrReverse(Value)
End Sub

'*******************************************************************************
'Reverse bytes in-place
'*******************************************************************************
Public Sub ReverseB()
    If m_sizeB <= 1 Then Exit Sub
    '
    Dim i As Long
    Dim e As Long:   e = m_sizeB - 1
    Dim b() As Byte: b = LeftB$(m_buffer, m_sizeB)
    Dim r() As Byte: ReDim r(0 To e)
    '
    For i = 0 To e
        r(e - i) = b(i)
    Next i
    MidB$(m_buffer, 1) = r
End Sub

'*******************************************************************************
'Substitute occurrences of 'findText' with 'replacementText' (wide characters)
'*******************************************************************************
Public Sub Substitute(ByRef findText As String _
                    , ByRef replacementText As String _
                    , Optional ByVal startW As Long = 1 _
                    , Optional ByVal maxCount As Long = -1 _
                    , Optional ByVal compMode As VbCompareMethod = vbBinaryCompare)
    Const maxNativeSliceW As Long = 8192
    If startW < 1 Then
        Err.Raise 9, TypeName(Me) & ".Substitute", "Invalid Start Index"
    ElseIf maxCount < -1 Then
        Err.Raise 5, TypeName(Me) & ".Substitute", "Invalid Count"
    End If
    '
    Dim sliceSizeW As Long
    Dim currSizeW As Long: currSizeW = m_sizeB \ 2
    Dim fLenW As Long:     fLenW = Len(findText)
    '
    If (maxCount = 0) Or (fLenW = 0) Or (startW > currSizeW) Then Exit Sub
    '
    sliceSizeW = currSizeW - startW + 1
    If compMode = vbBinaryCompare Then
        If fLenW > sliceSizeW Then Exit Sub
        startW = InStr(startW, m_buffer, findText, vbBinaryCompare)
        '
        sliceSizeW = currSizeW - startW + 1
        If (startW = 0) Or (fLenW > sliceSizeW) Then Exit Sub
        '
        If sliceSizeW > maxNativeSliceW Then
            Dim startB As Long: startB = (startW - 1) * 2 + 1
            SubstituteBytes findText, replacementText, startB, maxCount, True
            Exit Sub
        End If
    End If
    '
    Dim subText As String
    subText = VBA.Replace(Mid$(m_buffer, startW, sliceSizeW), findText _
                        , replacementText, 1, maxCount, compMode)
    Replace startW, sliceSizeW, subText
End Sub

'*******************************************************************************
'Substitute occurrences of 'findText' with 'replacementText' (bytes)
'*******************************************************************************
Public Sub SubstituteB(ByRef findText As String _
                     , ByRef replacementText As String _
                     , Optional ByVal startB As Long = 1 _
                     , Optional ByVal maxCount As Long = -1)
    If startB < 1 Then
        Err.Raise 9, TypeName(Me) & ".SubstituteB", "Invalid Start Index"
    ElseIf maxCount < -1 Then
        Err.Raise 5, TypeName(Me) & ".SubstituteB", "Invalid Count"
    End If
    If (maxCount = 0) Or (LenB(findText) = 0) Then Exit Sub
    SubstituteBytes findText, replacementText, startB, maxCount, False
End Sub

Private Sub SubstituteBytes(ByRef findText As String _
                          , ByRef replacementText As String _
                          , ByVal startB As Long _
                          , ByVal maxCount As Long _
                          , ByVal isWide As Boolean)
    Dim fLenB As Long
    If isWide Then fLenB = Len(findText) * 2 Else fLenB = LenB(findText)
    '
    Dim lastValidStartB As Long: lastValidStartB = m_sizeB - fLenB + 1
    If startB > lastValidStartB Then Exit Sub
    '
    Dim posB As Long: posB = FindNextB(startB, findText, isWide)
    If (posB = 0) Or (posB > lastValidStartB) Then Exit Sub
    '
    Dim rLenB As Long: rLenB = LenB(replacementText)
    Dim rCount As Long
    '
    If rLenB = fLenB Then 'No shifting
        Do
            MidB$(m_buffer, posB) = replacementText
            rCount = rCount + 1
            If (rCount = maxCount) Or (posB = lastValidStartB) Then Exit Sub
            posB = FindNextB(posB + fLenB, findText, isWide)
        Loop Until (posB = 0) Or (posB > lastValidStartB)
    ElseIf rLenB < fLenB Then 'Shrinking
        Dim writePosB As Long: writePosB = posB
        Dim readPosB As Long
        Dim gapB As Long
        '
        Do
            If rLenB > 0 Then
                MidB$(m_buffer, writePosB) = replacementText
                writePosB = writePosB + rLenB
            End If
            If posB = lastValidStartB Then
                m_sizeB = writePosB - 1
                Exit Sub
            End If
            '
            readPosB = posB + fLenB
            rCount = rCount + 1
            If rCount = maxCount Then Exit Do
            '
            posB = FindNextB(readPosB, findText, isWide)
            If (posB = 0) Or (posB > lastValidStartB) Then Exit Do
            '
            gapB = posB - readPosB
            If gapB > 0 Then
                MidB$(m_buffer, writePosB) = MidB$(m_buffer, readPosB, gapB)
                writePosB = writePosB + gapB
            End If
        Loop
        gapB = m_sizeB - readPosB + 1
        If gapB > 0 Then
            MidB$(m_buffer, writePosB) = MidB$(m_buffer, readPosB, gapB)
            writePosB = writePosB + gapB
        End If
        m_sizeB = writePosB - 1
    Else 'Expanding
        Dim diffB As Long: diffB = rLenB - fLenB
        Dim maxAllowed As Long: maxAllowed = (MAX_CAPACITY_B - m_sizeB) \ diffB
        Dim ub As Long: ub = 16
        Dim matches() As Long: ReDim matches(0 To ub - 1)
        Dim extraB As Long
        '
        Do
            If rCount = maxAllowed Then
                Err.Raise 14, TypeName(Me) & ".Substitute" _
                            & IIf(isWide, "", "B"), "Out of string space"
            End If
            If rCount = ub Then
                If ub And HIGH_BIT Then ub = MAX_CAPACITY_B Else ub = ub * 2
                ReDim Preserve matches(0 To ub - 1)
            End If
            matches(rCount) = posB
            rCount = rCount + 1
            If (rCount = maxCount) Or (posB = lastValidStartB) Then Exit Do
            posB = FindNextB(posB + fLenB, findText, isWide)
        Loop Until (posB = 0) Or (posB > lastValidStartB)
        '
        extraB = rCount * diffB
        If extraB > m_capacityB - m_sizeB Then
            EnsureCapacityB m_sizeB + extraB
        End If
        '
        Dim oldEndB As Long: oldEndB = m_sizeB
        Dim shiftB As Long:  shiftB = extraB
        Dim mPosB As Long
        Dim mEndB As Long
        Dim i As Long
        '
        For i = rCount - 1 To 0 Step -1
            mPosB = matches(i)
            mEndB = mPosB + fLenB
            gapB = oldEndB - mEndB + 1
            If gapB > 0 Then
                MidB$(m_buffer, mEndB + shiftB) = MidB$(m_buffer, mEndB, gapB)
            End If
            shiftB = shiftB - diffB
            MidB$(m_buffer, mPosB + shiftB) = replacementText
            oldEndB = mPosB - 1
        Next i
        m_sizeB = m_sizeB + extraB
    End If
End Sub

Private Function FindNextB(ByVal startB As Long _
                         , ByRef findText As String _
                         , ByVal isWide As Boolean) As Long
    If isWide Then
        FindNextB = InStr(startB \ 2 + 1, m_buffer, findText, vbBinaryCompare)
        If FindNextB > 0 Then FindNextB = FindNextB * 2 - 1
    Else
        FindNextB = InStrB(startB, m_buffer, findText, vbBinaryCompare)
    End If
End Function

'*******************************************************************************
'Return a substring of wide characters
'*******************************************************************************
Public Function Substring(ByVal startW As Long _
                        , Optional ByVal sizeW As Long = &H7FFFFFFF) As String
    Dim currSizeW As Long: currSizeW = m_sizeB \ 2
    '
    If startW < 1 Then
        Err.Raise 9, TypeName(Me) & ".Substring", "Invalid Start Index"
    ElseIf sizeW < 0 Then
        Err.Raise 5, TypeName(Me) & ".Substring", "Invalid Length / Size"
    ElseIf sizeW = 0 Or startW > currSizeW Then
        Exit Function
    End If
    '
    Dim maxSizeW As Long: maxSizeW = currSizeW - startW + 1
    '
    If sizeW > maxSizeW Then sizeW = maxSizeW
    Substring = Mid$(m_buffer, startW, sizeW)
End Function

'*******************************************************************************
'Return a substring of bytes
'*******************************************************************************
Public Function SubstringB(ByVal startB As Long _
                         , Optional ByVal sizeB As Long = &H7FFFFFFF) As String
    If startB < 1 Then
        Err.Raise 9, TypeName(Me) & ".SubstringB", "Invalid Start Index"
    ElseIf sizeB < 0 Then
        Err.Raise 5, TypeName(Me) & ".SubstringB", "Invalid Length / Size"
    ElseIf sizeB = 0 Or startB > m_sizeB Then
        Exit Function
    End If
    '
    Dim maxSizeB As Long: maxSizeB = m_sizeB - startB + 1
    '
    If sizeB > maxSizeB Then sizeB = maxSizeB
    SubstringB = MidB$(m_buffer, startB, sizeB)
End Function

'===============================================================================
'Return the capacity in wide characters
'===============================================================================
Public Property Get Capacity() As Long
    Capacity = m_capacityB \ 2
End Property

'===============================================================================
'Return the capacity in bytes
'===============================================================================
Public Property Get CapacityB() As Long
    CapacityB = m_capacityB
End Property

'===============================================================================
'Return the number of used wide characters
'===============================================================================
Public Property Get Length() As Long
    Length = m_sizeB \ 2
End Property

'===============================================================================
'Return the number of used bytes
'===============================================================================
Public Property Get LengthB() As Long
    LengthB = m_sizeB
End Property

'===============================================================================
'Default class member. 'Buffer.Value' can also be accessed as 'Buffer'
'Open class in a text editor to see: Attribute Value.VB_UserMemId = 0
'===============================================================================
'@DefaultMember
Public Property Get Value() As String
Attribute Value.VB_UserMemId = 0
'Attribute Value.VB_UserMemId = 0
    If m_sizeB > 0 Then
        Value = LeftB$(m_buffer, m_sizeB)
    End If
End Property
Public Property Let Value(ByRef newValue As String)
    Dim nLenB As Long: nLenB = LenB(newValue)
    If nLenB > 0 Then
        If nLenB > m_capacityB Then EnsureCapacityB nLenB
        MidB$(m_buffer, 1) = newValue
    End If
    m_sizeB = nLenB
End Property
