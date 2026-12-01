# VBA-StringBuffer

`StringBuffer` is a pure-VBA class for fast string concatenation and in-place text or binary manipulation on **Windows and Mac** (zero API dependencies). Works internally using the fast `MidB$` statement. It natively supports both standard 2-byte wide characters (UTF-16LE) and 1-byte / multi-byte sequences (ASCII, ANSI, UTF-8, raw binary, including odd byte lengths).

## Key Features

* Replaces repeated string reallocations with pre-allocated capacity and fast in-place `MidB$` writes.
* Dual API: Wide methods have a `*B` Byte Counterpart e.g. ```Insert``` (wide) and ```InsertB``` (byte)
* Cross-Platform native VBA: No `Declare` statements - runs natively on 32-bit and 64-bit across Windows and macOS.
* High-Speed Substitutions: `Substitute` and `SubstituteB` avoid `VBA.Replace`'s quadratic reallocation slowdown on large strings.
* Default `Value` Member (`Get` / `Let`): Read or assign buffer contents directly (`buff = "text"` / `s = buff`), reusing existing allocated capacity.

## Installation

Just import **[StringBuffer.cls](src/StringBuffer.cls)** into your VBA project (**File > Import File...** in the VBA Editor so the default-member attribute on `Value` is preserved).

## Methods & Properties

All positions are 1-based. Standard members work with 2-byte wide characters (`W` parameters), while `*B` counterparts work with individual bytes (`B` parameters).

### Properties

* `Value` *(Get / Let, default member)*
  - Gets or sets the buffer's string content. Assigning a new string reuses already allocated capacity if it fits (`buff = vbNullString` clears the text while keeping the buffer space for reuse).
* `Length` / `LengthB` *(Get)*
  - Used length in wide characters or bytes.
* `Capacity` / `CapacityB` *(Get)*
  - Total allocated capacity in wide characters or bytes.

### Methods

* `Append(textToAppend)`
  - Appends text to the end of the buffer. Works with wide strings, byte/UTF-8 strings, and odd byte lengths.
* `Insert(startW, textToInsert)` / `InsertB(startB, textToInsert)`
  - Inserts text at a character or byte position, shifting trailing content right. Passing `Length + 1` / `LengthB + 1` (e.g. `1` on an empty buffer) appends at the end.
* `Delete(startW, sizeW)` / `DeleteB(startB, sizeB)`
  - Removes up to `size` characters or bytes starting at `start` and shifts any remaining text left. Safely clips `size` if it goes past the end.
* `Overwrite(startW, overwriteText, [sizeW])` / `OverwriteB(startB, overwriteText, [sizeB])`
  - Overwrites existing characters or bytes in-place (like VBA's `Mid$` / `MidB$` statement) without shifting text or changing the buffer length. Optional `size` caps how much is written.
* `Replace(startW, sizeW, replacementText)` / `ReplaceB(startB, sizeB, replacementText)`
  - Replaces a slice of `size` characters or bytes starting at `start` with `replacementText`, growing or shrinking the buffer as needed (`size = 0` inserts; an empty string deletes).
* `Substitute(findText, replacementText, [startW = 1], [maxCount = -1], [compMode = vbBinaryCompare])` / `SubstituteB(findText, replacementText, [startB = 1], [maxCount = -1])`
  - Finds and replaces occurrences of `findText` starting from `start`. Unlike `VBA.Replace`, any text before `start` is kept intact. `Substitute` also supports case-insensitive matching via `vbTextCompare`.
* `Substring(startW, [sizeW])` / `SubstringB(startB, [sizeB])`
  - Returns a portion of the buffer starting at `start`. If `size` is omitted (or exceeds the remaining length), returns everything up to the end of the buffer.
* `Reverse([failIfOddByte = True])` / `ReverseB()`
  - Reverses wide characters or individual bytes in-place. By default, `Reverse` raises an error if the buffer holds an odd number of bytes (`ReverseB` handles any byte length).
* `EnsureCapacity(minimumCapacityW)` / `EnsureCapacityB(minimumCapacityB)`
  - Pre-allocates buffer space in wide characters or bytes if the current capacity is smaller.
* `Reset()`
  - Clears the buffer and frees its allocated memory.

## Usage

Create a new instance of `StringBuffer` and start calling its methods:

```vba
Dim buff As New StringBuffer
```

### Example 1: Working with Text (Wide Characters)

```vba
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
```

### Example 2: Working with Bytes / UTF-8

```vba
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
```

### Example 3: Converting a 2D Array to Tab-Delimited Text

See **[DEMO_General.bas](src/demo/DEMO_General.bas)** for the full code:

```vba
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
```

## Notes

* `StringBuffer` is especially useful when doing lots of concatenations in a loop — for example, appending 1 character at a time a million times takes about 15 milliseconds on Windows.
* Download **[VBA StringBuffer_Demo.xlsm](VBA%20StringBuffer_Demo.xlsm)** (or check **[src/demo](src/demo)**) to test `Append` speed and compare saved benchmark results.
* A full unit test suite is included in **[TestStringBuffer.bas](src/test/TestStringBuffer.bas)** (`RunAllStringBufferTests`).

## License

MIT License

Copyright (c) 2019 Ion Cristian Buse

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.