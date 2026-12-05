Attribute VB_Name = "Writer_Usage"
Option Explicit

Private Type SafeArrayBound
    elementCount As Long
    lowerBound As Long
End Type

Private Type ArrayVariant
    variantType As Integer
    reserved1 As Integer
    reserved2 As Integer
    reserved3 As Integer
    arrayPtr As LongPtr
End Type

Private Declare PtrSafe Function SafeArrayCreate Lib "oleaut32.dll" ( _
    ByVal elementType As Integer, ByVal dimensions As Long, _
    ByRef firstBound As SafeArrayBound) As LongPtr

Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" ( _
    ByVal destination As LongPtr, ByRef source As ArrayVariant, ByVal byteCount As LongPtr)

' Run with WorksheetWriter imported. Removing the writer makes WriteResult unresolved.
' The Value2 parity checks compare both write paths with direct assignments.
' Returning early for zero rows makes the Err.Number comparison fail.
' All writes go to a new workbook. A failure leaves it open for inspection.
Public Sub VerifyWorksheetWriter()
    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1:H8").Value2 = "untouched"

    WriteResult ws.Range("B2:C3"), "scalar"
    Require ws.Range("B2").Value2 = "scalar", "Scalar did not reach the anchor."
    WriteResult ws.Range("B2:C3"), Empty
    Require IsEmpty(ws.Range("B2").Value2), "Scalar Empty did not clear the anchor."

    Dim mixed As Variant
    ReDim mixed(-2 To -1, 4 To 6) As Variant
    mixed(-2, 4) = "fresh"
    mixed(-2, 5) = 42
    mixed(-2, 6) = True
    mixed(-1, 4) = Empty
    mixed(-1, 5) = CVErr(xlErrNA)
    mixed(-1, 6) = 2.5
    WriteResult ws.Range("D3"), mixed
    Require ws.Range("D3").Value2 = "fresh", "Mixed rectangle text is misplaced."
    Require ws.Range("E3").Value2 = 42, "Mixed rectangle number is misplaced."
    Require VarType(ws.Range("F3").Value2) = vbBoolean, "Boolean type was lost."
    Require ws.Range("F3").Value2 = True, "Mixed rectangle Boolean is misplaced."
    Require IsEmpty(ws.Range("D4").Value2), "Empty array cell did not clear its destination."
    Require IsError(ws.Range("E4").Value2), "Worksheet error type was lost."
    Require CStr(ws.Range("E4").Value2) = CStr(CVErr(xlErrNA)), "Worksheet error changed."
    Require ws.Range("F4").Value2 = 2.5, "Mixed rectangle decimal is misplaced."

    Dim oneRow As Variant
    ReDim oneRow(3 To 3, -1 To 1) As Variant
    oneRow(3, -1) = "left"
    oneRow(3, 0) = "middle"
    oneRow(3, 1) = "right"
    WriteResult ws.Range("B6"), oneRow
    Require ws.Range("B6").Value2 = "left", "1x3 first element is misplaced."
    Require ws.Range("C6").Value2 = "middle", "1x3 middle element is misplaced."
    Require ws.Range("D6").Value2 = "right", "1x3 last element is misplaced."

    Dim oneColumn As Variant
    ReDim oneColumn(5 To 6, 0 To 0) As Variant
    oneColumn(5, 0) = "top"
    oneColumn(6, 0) = "bottom"
    WriteResult ws.Range("F6"), oneColumn
    Require ws.Range("F6").Value2 = "top", "2x1 first element is misplaced."
    Require ws.Range("F7").Value2 = "bottom", "2x1 last element is misplaced."

    Dim unallocated() As Variant
    WriteResult ws.Range("G7"), (unallocated)
    WriteResult ws.Range("G7"), Array()

    Dim noColumns As Variant
    MakeEmptyRectangle noColumns, 2, 0
    WriteResult ws.Range("G7"), noColumns

    Dim cube As Variant
    ReDim cube(1 To 1, 1 To 1, 1 To 1) As Variant
    ExpectUnsupportedRank ws.Range("G7"), Array(1, 2)
    ExpectUnsupportedRank ws.Range("G7"), cube

    Require Application.CountIf(ws.Range("A1:H8"), "untouched") = 52, _
        "A write extended beyond its expected footprint."
    Require ws.UsedRange.Address = "$A$1:$H$8", "A write extended beyond the test block."

    VerifyValue2Parity ws
    VerifyZeroRowParity ws, 2
    VerifyZeroRowParity ws, 0
    wb.Close SaveChanges:=False
    Debug.Print "Worksheet writer checks passed."
End Sub

Private Sub VerifyValue2Parity(ByVal ws As Worksheet)
    Dim writerCells As Range, referenceCells As Range
    Set writerCells = ws.Range("J2:K5")
    Set referenceCells = ws.Range("M2:N5")
    writerCells.NumberFormat = "General"
    referenceCells.NumberFormat = "General"
    writerCells.Columns(2).NumberFormat = "@"
    referenceCells.Columns(2).NumberFormat = "@"

    Dim values As Variant
    ReDim values(1 To 2, 1 To 2) As Variant
    values(1, 1) = "00123"
    values(1, 2) = "00123"
    values(2, 1) = "=1+1"
    values(2, 2) = "=1+1"

    ' Use the first two rows for scalar writes and the last two for a single bulk write.
    Dim rowIndex As Long, columnIndex As Long, sample As Variant
    For rowIndex = 1 To 2
        For columnIndex = 1 To 2
            sample = values(rowIndex, columnIndex)
            WriteResult writerCells.Cells(rowIndex, columnIndex), sample
            referenceCells.Cells(rowIndex, columnIndex).Value2 = sample
        Next columnIndex
    Next rowIndex

    WriteResult writerCells.Cells(3, 1), values
    referenceCells.Cells(3, 1).Resize(2, 2).Value2 = values
    writerCells.Calculate
    referenceCells.Calculate

    For rowIndex = 1 To writerCells.Rows.Count
        For columnIndex = 1 To writerCells.Columns.Count
            RequireSameCell writerCells.Cells(rowIndex, columnIndex), _
                referenceCells.Cells(rowIndex, columnIndex)
        Next columnIndex
    Next rowIndex
End Sub

Private Sub VerifyZeroRowParity(ByVal ws As Worksheet, ByVal columns As Long)
    Const Sentinel As String = "zero-row sentinel"
    Dim values As Variant, writerCells As Range, referenceCells As Range
    MakeEmptyRectangle values, 0, columns
    Set writerCells = ws.Range("B10:C11")
    Set referenceCells = ws.Range("E10:F11")
    writerCells.Value2 = Sentinel
    referenceCells.Value2 = Sentinel

    Dim nativeError As Long, writerError As Long
    On Error Resume Next
    referenceCells.Cells(1, 1).Resize(0, columns).Value2 = values
    nativeError = Err.Number
    Err.Clear
    WriteResult writerCells.Cells(1, 1), values
    writerError = Err.Number
    On Error GoTo 0

    Require nativeError <> 0, "Native Resize accepted zero rows."
    Require writerError = nativeError, _
        "Zero-row Err.Number differs (writer " & writerError & ", native " & nativeError & ")."
    Require Application.CountIf(writerCells, Sentinel) = writerCells.Count, _
        "WriteResult changed a zero-row sentinel."
    Require Application.CountIf(referenceCells, Sentinel) = referenceCells.Count, _
        "Native Resize changed a zero-row sentinel."
End Sub

Private Sub MakeEmptyRectangle(ByRef values As Variant, ByVal rows As Long, ByVal columns As Long)
    Dim bounds(0 To 1) As SafeArrayBound
    bounds(0).elementCount = rows
    bounds(0).lowerBound = 1
    bounds(1).elementCount = columns
    bounds(1).lowerBound = 1

    ' Transfer the rank-two SAFEARRAY to a fresh Variant. VBA owns and frees it.
    Dim header As ArrayVariant
    header.variantType = vbArray Or vbVariant
    header.arrayPtr = SafeArrayCreate(vbVariant, 2, bounds(0))
    Require header.arrayPtr <> 0, "SafeArrayCreate failed for " & rows & " by " & columns & "."
    CopyMemory VarPtr(values), header, LenB(header)

    Require LBound(values, 1) = 1 And UBound(values, 1) = rows, "Fixture row bounds differ."
    Require LBound(values, 2) = 1 And UBound(values, 2) = columns, "Fixture column bounds differ."
End Sub

Private Sub RequireSameCell(ByVal actual As Range, ByVal expected As Range)
    Dim actualValue As Variant, expectedValue As Variant, cellAddress As String
    actualValue = actual.Value2
    expectedValue = expected.Value2
    cellAddress = actual.Address
    Require VarType(actualValue) = VarType(expectedValue), "Value2 type differs at " & cellAddress
    Require actualValue = expectedValue, "Value2 value differs at " & cellAddress
    Require actual.NumberFormat = expected.NumberFormat, "NumberFormat differs at " & cellAddress
    Require actual.HasFormula = expected.HasFormula, "HasFormula differs at " & cellAddress
End Sub

Private Sub ExpectUnsupportedRank(ByVal anchor As Range, ByVal value As Variant)
    Dim errorNumber As Long
    On Error Resume Next
    WriteResult anchor, value
    errorNumber = Err.Number
    On Error GoTo 0
    Require errorNumber = vbObjectError + 513, "Expected the unsupported array rank error."
End Sub

Private Sub Require(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise vbObjectError + 514, "VerifyWorksheetWriter", message
End Sub
