Attribute VB_Name = "WorksheetWriter"
Option Explicit

Private Const UnsupportedArrayRank As Long = vbObjectError + 513

' Write a scalar or a two-dimensional array starting at the anchor's first cell.
' Empty arrays leave the worksheet untouched.
Public Sub WriteResult(ByVal anchor As Range, ByVal value As Variant)
    If Not IsArray(value) Then
        anchor.Cells(1, 1).Value2 = value
        Exit Sub
    End If

    Dim firstRow As Long, lastRow As Long
    Dim firstColumn As Long, lastColumn As Long
    Dim unusedLower As Long, unusedUpper As Long

    If Not TryBounds(value, 1, firstRow, lastRow) Then Exit Sub
    If lastRow < firstRow Then Exit Sub

    If Not TryBounds(value, 2, firstColumn, lastColumn) Or _
            TryBounds(value, 3, unusedLower, unusedUpper) Then
        Err.Raise UnsupportedArrayRank, "WriteResult", "Expected a two-dimensional array."
    End If
    If lastColumn < firstColumn Then Exit Sub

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
