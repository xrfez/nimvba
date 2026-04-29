Attribute VB_Name = "Ranges_Usage"
' =============================================================================
' Ranges_Usage.bas — Hand-written VBA usage examples for NimRanges.dll
'
' SETUP
' -----
' 1. Compile NimRanges.dll on Windows:
'      nim c --app:lib --noMain --gc:orc -d:release -o:NimRanges.dll ranges.nim
' 2. Import Ranges.bas  (auto-generated Declare stmts).
' 3. Import this file.
' 4. Call nimvbaInit() once before any other Nim function.
' =============================================================================

Option Explicit

' ---------------------------------------------------------------------------
' Range transformation helpers
' ---------------------------------------------------------------------------
Sub Demo_ScaleRange()
    nimvbaInit

    ' Read a block of numbers from the sheet
    Dim grid As Variant
    grid = Range("A1:D10").Value

    ' Scale every cell by a factor (computed in Nim)
    Dim scaled As Variant
    scaled = nimScaleRange(grid, 2.5)
    Range("F1:I10").Value = scaled
End Sub

Sub Demo_SumRows()
    nimvbaInit

    ' Sum each row in a grid — result is a 1-D column vector
    Dim grid As Variant
    grid = Range("A1:D5").Value      ' 5 rows × 4 cols

    Dim sums As Variant
    sums = nimSumRows(grid)
    Range("F1").Resize(5, 1).Value = sums   ' one sum per row
End Sub

Sub Demo_SumCols()
    nimvbaInit

    Dim grid As Variant
    grid = Range("A1:D5").Value      ' 5 rows × 4 cols

    Dim sums As Variant
    sums = nimSumCols(grid)
    Range("A7").Resize(1, 4).Value = sums   ' one sum per column
End Sub

' ---------------------------------------------------------------------------
' Statistical helpers on a range
' ---------------------------------------------------------------------------
Sub Demo_RangeStats()
    nimvbaInit

    Dim data As Variant
    data = Range("A1:A20").Value   ' column of numbers

    Debug.Print "Mean   = " & nimRangeMean(data)
    Debug.Print "StdDev = " & nimRangeStdDev(data)
End Sub

' ---------------------------------------------------------------------------
' All-in-one smoke test
' ---------------------------------------------------------------------------
Sub RunRangeDemos()
    nimvbaInit
    Demo_ScaleRange
    Demo_SumRows
    Demo_SumCols
    MsgBox "Range demos completed."
End Sub
