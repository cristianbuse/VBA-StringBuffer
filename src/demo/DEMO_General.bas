Attribute VB_Name = "DEMO_General"
Option Explicit
Option Private Module

Private Const MODULE_NAME As String = "DEMO_General"

'*******************************************************************************
'Converts an array of Variants into a tab delimited text
'*******************************************************************************
Public Function TabDelimitedTextFrom2DArray(ByRef arr As Variant) As String
    Const methodName As String = "TabDelimitedTextFrom2DArray"
    '
    If GetDimensionsCount(arr) <> 2 Then
        Err.Raise 5, MODULE_NAME & "." & methodName, "Expected 2D Array"
    End If
    '
    Dim i As Long
    Dim j As Long
    Dim lowerRowBound As Long: lowerRowBound = LBound(arr, 1)
    Dim upperRowBound As Long: upperRowBound = UBound(arr, 1)
    Dim lowerColBound As Long: lowerColBound = LBound(arr, 2)
    Dim upperColBound As Long: upperColBound = UBound(arr, 2)
    Dim buff As New StringBuffer
    '
    On Error GoTo ErrorHandler
    For i = lowerRowBound To upperRowBound
        For j = lowerColBound To upperColBound
            If IsNull(arr(i, j)) Then
                buff.Append "NULL"
            Else
                buff.Append CStr(arr(i, j))
            End If
            If j < upperColBound Then buff.Append vbTab
        Next j
        If i < upperRowBound Then buff.Append vbNewLine
    Next i
    '
    TabDelimitedTextFrom2DArray = buff.Value
Exit Function
ErrorHandler:
    Err.Raise Err.Number, MODULE_NAME & "." & methodName, "Invalid Array Value"
End Function

'*******************************************************************************
'Returns the Number of dimensions for an input array
'*******************************************************************************
Public Function GetDimensionsCount(ByVal inputArray As Variant) As Long
    Dim dimensionIndex As Long
    Dim dimensionBound As Long
    '
    'Increse the dimension index and loop until an error occurs
    On Error GoTo FinalDimension
    For dimensionIndex = 1 To 60000
       dimensionBound = LBound(inputArray, dimensionIndex)
    Next dimensionIndex
Exit Function
FinalDimension:
    GetDimensionsCount = dimensionIndex - 1
End Function

Sub BufferMethodsDemo()
    Dim buff As New StringBuffer
    '
    buff.Append "ABFGH"
    Debug.Print buff.Value           'ABFGH
    '
    buff.Insert 3, "CDE"
    Debug.Print buff                 'ABCDEFGH (Value is the default member)
    '
    buff.Reverse
    Debug.Print buff                 'HGFEDCBA
    '
    buff.Overwrite 2, "XX"
    Debug.Print buff                 'HXXEDCBA (in-place overwrite, no shifting)
    '
    buff.Replace 2, 2, "123"
    Debug.Print buff                 'H123EDCBA (slice replacement, shifts tail)
    '
    buff.Substitute "123", "GF"
    Debug.Print buff                 'HGFEDCBA (substring substitution)
    '
    buff.Reverse
    Debug.Print buff                 'ABCDEFGH
    '
    buff.Delete 6, 2
    Debug.Print buff                 'ABCDEH
    '
    Debug.Print buff.Substring(2, 3) 'BCD
    Debug.Print buff.Substring(4)    'DEH
End Sub

Sub ByteBufferDemo()
    Dim buff As New StringBuffer
    Dim utf8Euro As String
    '
    'UTF-8 bytes for the Euro sign (€): 0xE2 0x82 0xAC (3 bytes - odd byte length)
    utf8Euro = ChrB$(&HE2) & ChrB$(&H82) & ChrB$(&HAC)
    '
    'ASCII bytes for "P: $9" (5 bytes)
    buff.Append ChrB$(&H50) & ChrB$(&H3A) & ChrB$(&H20) & ChrB$(&H24) & ChrB$(&H39)
    Debug.Print buff.LengthB '5
    '
    'Replace 1-byte '$' (0x24) with 3-byte UTF-8 '€' -> 7 bytes total
    buff.SubstituteB ChrB$(&H24), utf8Euro
    Debug.Print buff.LengthB '7
    '
    'Extract the 3-byte UTF-8 symbol at byte position 4
    Debug.Print buff.SubstringB(4, 3) = utf8Euro 'True
    '
    'Copy directly into a Byte array
    Dim rawBytes() As Byte
    rawBytes = buff.Value
    Debug.Print UBound(rawBytes) - LBound(rawBytes) + 1 '7
End Sub
