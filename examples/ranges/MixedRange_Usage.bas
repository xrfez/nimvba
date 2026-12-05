Attribute VB_Name = "MixedRange_Usage"
Option Explicit

' Without this module there is no mixed worksheet acceptance macro.
' A pass-through wrapper fails at B5. A 5 x 2 return fails the 2 x 5 shape check.
' Scalar controls for B5: a boxed input fails the shape check, a changed input
' or source fails its own comparison, and a skipped write leaves H5 pending.
Public Sub VerifyMixedRange()
    VerifyMixedRangeWithCallback "DoubleWorksheetNumbers"
End Sub

Public Sub VerifyMixedRangeWithCallback(ByVal callbackName As String)
    Dim macroName As String
    macroName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & callbackName

    Dim wb As Workbook, ws As Worksheet
    Set wb = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "Mixed Range Verification"
    ws.Columns("A:M").ColumnWidth = 13
    ws.Columns("N").ColumnWidth = 10
    ws.Columns("O").ColumnWidth = 64
    ws.Range("B2").Value2 = "Source"
    ws.Range("H2").Value2 = "Result"
    ws.Range("N2").Value2 = "Status"
    ws.Range("O2").Value2 = "Details"
    ws.Range("O4:O17").WrapText = True

    ws.Range("B5").Value2 = -2.5

    ws.Range("B8").Value2 = 3
    ws.Range("C8").Value2 = "plain text"
    ws.Range("D8").Value2 = True
    ws.Range("E8").Value2 = CVErr(xlErrNA)

    ws.Range("B11").Value2 = -4.25
    ws.Range("B13").Value2 = False
    ws.Range("B14").Value2 = CVErr(xlErrDiv0)

    ws.Range("B17").Value2 = 1.25
    ws.Range("C17").Value2 = ChrW(&H96EA) & " caf" & ChrW(&HE9)
    ws.Range("D17").Value2 = CVErr(xlErrValue)
    ws.Range("F17").Value2 = -7
    ws.Range("B18").Value2 = False
    ws.Range("C18").Value2 = 0
    ws.Range("D18,J18").NumberFormat = "@"
    ws.Range("D18").Value2 = "00123"
    ws.Range("E18").Value2 = CVErr(xlErrRef)
    ws.Range("F18").Value2 = 9.5

    VerifyCase ws, macroName, "Scalar", "B5", "H5", 4
    VerifyCase ws, macroName, "1 x 4", "B8:E8", "H8", 7
    VerifyCase ws, macroName, "4 x 1", "B11:B14", "H11", 10
    VerifyCase ws, macroName, "2 x 5", "B17:F18", "H17", 16

    ws.Range("B1").Value2 = "Cases passed: " & _
        Application.CountIf(ws.Range("N4:N16"), "PASS") & " / 4"
    ws.Rows("4:17").AutoFit
End Sub

Private Sub VerifyCase(ByVal ws As Worksheet, ByVal macroName As String, ByVal caseName As String, _
        ByVal sourceAddress As String, ByVal outputAddress As String, ByVal reportRow As Long)
    Dim source As Range, destination As Range, rows As Long, columns As Long
    Dim original As Variant, inputValue As Variant, result As Variant, phase As String
    On Error GoTo Failed
    phase = "Prepare fixture"
    ws.Cells(reportRow, 2).Value2 = caseName
    Set source = ws.Range(sourceAddress)
    rows = source.Rows.Count
    columns = source.Columns.Count
    Set destination = ws.Range(outputAddress).Resize(rows, columns)
    destination.Value2 = "pending"
    original = source.Value2
    inputValue = source.Value2

    phase = "Run " & macroName
    result = Application.Run(macroName, inputValue)
    phase = "Return shape"
    CheckShape result, rows, columns
    ' Application.Run can copy arguments. Inspect the verifier's own Variant.
    phase = "Input Variant shape after Application.Run"
    CheckShape inputValue, rows, columns
    phase = "WriteResult at " & outputAddress
    WriteResult destination.Cells(1, 1), result

    Dim rowIndex As Long, columnIndex As Long, originalCell As Variant, expected As Variant
    Dim sourceCell As Range, outputCell As Range
    For rowIndex = 1 To rows
        For columnIndex = 1 To columns
            Set sourceCell = source.Cells(rowIndex, columnIndex)
            Set outputCell = destination.Cells(rowIndex, columnIndex)
            originalCell = ValueAt(original, rowIndex, columnIndex)
            expected = originalCell
            phase = "Input Variant after Application.Run at " & sourceCell.Address(False, False)
            CheckValue ValueAt(inputValue, rowIndex, columnIndex), originalCell
            phase = "Source Value2 at " & sourceCell.Address(False, False)
            CheckValue sourceCell.Value2, originalCell

            If VarType(originalCell) = vbDouble Then expected = originalCell * 2#
            phase = "Return value for " & sourceCell.Address(False, False)
            CheckValue ValueAt(result, rowIndex, columnIndex), expected
            phase = "Written Value2 at " & outputCell.Address(False, False)
            CheckValue outputCell.Value2, expected
        Next columnIndex
    Next rowIndex

    ws.Cells(reportRow, 14).Value2 = "PASS"
    Exit Sub

Failed:
    Dim details As String
    details = phase & " (" & Err.Number & "): " & Err.Description
    ws.Cells(reportRow, 14).Value2 = "FAIL"
    ws.Cells(reportRow, 15).Value2 = details
End Sub

Private Sub CheckShape(ByRef value As Variant, ByVal rows As Long, ByVal columns As Long)
    If rows = 1 And columns = 1 Then
        If IsArray(value) Then Fail "Expected a scalar, got an array."
        Exit Sub
    End If

    Dim actualRows As Long, actualColumns As Long, depth As Long
    Dim hasRows As Boolean, hasColumns As Boolean, hasDepth As Boolean
    hasRows = TryLength(value, 1, actualRows)
    hasColumns = TryLength(value, 2, actualColumns)
    hasDepth = TryLength(value, 3, depth)
    If Not hasRows Or Not hasColumns Or hasDepth Then
        Fail "Expected a two-dimensional " & rows & " x " & columns & " array, got " & _
            TypeName(value) & " with dimension 1/2/3 present: " & _
            hasRows & "/" & hasColumns & "/" & hasDepth & "."
    End If
    If actualRows <> rows Or actualColumns <> columns Then
        Fail "Expected " & rows & " x " & columns & _
            ", got " & actualRows & " x " & actualColumns & "."
    End If
End Sub

Private Function TryLength(ByRef value As Variant, ByVal dimension As Long, _
        ByRef length As Long) As Boolean
    On Error Resume Next
    length = UBound(value, dimension) - LBound(value, dimension) + 1
    TryLength = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Function ValueAt(ByRef value As Variant, ByVal rowIndex As Long, _
        ByVal columnIndex As Long) As Variant
    If IsArray(value) Then
        ValueAt = value(LBound(value, 1) + rowIndex - 1, LBound(value, 2) + columnIndex - 1)
    Else
        ValueAt = value
    End If
End Function

Private Sub CheckValue(ByVal actual As Variant, ByVal expected As Variant)
    If VarType(actual) <> VarType(expected) Then
        Fail "Expected " & DescribeValue(expected) & ", got type " & TypeName(actual) & "."
    End If

    Dim matches As Boolean
    Select Case VarType(expected)
        Case vbError, vbString
            ' CStr exposes the numeric code of a worksheet error.
            matches = StrComp(CStr(actual), CStr(expected), vbBinaryCompare) = 0
        Case Else
            matches = (actual = expected)
    End Select
    If Not matches Then
        Fail "Expected " & DescribeValue(expected) & ", got " & DescribeValue(actual) & "."
    End If
End Sub

Private Function DescribeValue(ByVal value As Variant) As String
    DescribeValue = TypeName(value) & " [" & CStr(value) & "]"
End Function

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 515, "VerifyMixedRange", message
End Sub
