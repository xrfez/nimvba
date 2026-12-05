Attribute VB_Name = "WorksheetWriter"
Option Explicit

Private Const UnsupportedArrayRank As Long = vbObjectError + 513

' Write a scalar or a two-dimensional array starting at the anchor's first cell.
' Arrays without row bounds leave the sheet untouched.
' A rank-two array with zero rows propagates the native Resize error.
Public Sub WriteResult(ByVal anchor As Range, ByVal value As Variant)
    If Not IsArray(value) Then
        anchor.Cells(1, 1).Value2 = value
        Exit Sub
    End If

    Dim firstRow As Long, lastRow As Long
    Dim firstColumn As Long, lastColumn As Long
    Dim unusedLower As Long, unusedUpper As Long

    If Not TryBounds(value, 1, firstRow, lastRow) Then Exit Sub

    If Not TryBounds(value, 2, firstColumn, lastColumn) Or _
            TryBounds(value, 3, unusedLower, unusedUpper) Then
        ' Keep the no-op for empty arrays such as Array().
        If lastRow < firstRow Then Exit Sub
        Err.Raise UnsupportedArrayRank, "WriteResult", "Expected a two-dimensional array."
    End If
    If lastColumn < firstColumn And lastRow >= firstRow Then Exit Sub

    anchor.Cells(1, 1).Resize(lastRow - firstRow + 1, lastColumn - firstColumn + 1).Value2 = value
End Sub

Private Function TryBounds(ByRef value As Variant, ByVal dimension As Long, _
        ByRef lower As Long, ByRef upper As Long) As Boolean
    On Error Resume Next
    lower = LBound(value, dimension)
    upper = UBound(value, dimension)
    TryBounds = (Err.Number = 0)
    On Error GoTo 0
End Function
