Attribute VB_Name = "Arrays_Usage"
' =============================================================================
' Arrays_Usage.bas — Hand-written VBA usage examples for NimArrays.dll
'
' SETUP
' -----
' 1. Compile NimArrays.dll on Windows:
'      nim c --app:lib --noMain --gc:orc -d:release -o:NimArrays.dll arrays.nim
' 2. Import Arrays.bas  (auto-generated Declare stmts).
' 3. Import this file.
' 4. Call nimvbaInit() once before any other Nim function.
' =============================================================================

Option Explicit

' ---------------------------------------------------------------------------
' 1-D array helpers
' ---------------------------------------------------------------------------
Sub Demo_Sort()
    nimvbaInit

    Dim arr(0 To 4) As Double
    arr(0) = 5# : arr(1) = 2# : arr(2) = 8# : arr(3) = 1# : arr(4) = 9#
    Dim v As Variant : v = arr

    Dim sorted As Variant
    sorted = nimSort(v)
    Range("A1").Resize(1, 5).Value = sorted    ' 1, 2, 5, 8, 9

    Debug.Print "Min = " & nimMin1D(v)          ' 1.0
    Debug.Print "Max = " & nimMax1D(v)          ' 9.0
    Debug.Print "Sum = " & nimSum1D(v)          ' 25.0
End Sub

Sub Demo_Normalize()
    nimvbaInit

    Dim arr(0 To 3) As Double
    arr(0) = 10# : arr(1) = 20# : arr(2) = 30# : arr(3) = 40#
    Dim v As Variant : v = arr

    ' Normalise to [0,1]
    Dim normed As Variant
    normed = nimNormalize(v)
    Range("A1").Resize(1, 4).Value = normed    ' 0, 0.333, 0.666, 1.0
End Sub

Sub Demo_Dot()
    nimvbaInit

    Dim a(0 To 2) As Double : a(0) = 1# : a(1) = 2# : a(2) = 3#
    Dim b(0 To 2) As Double : b(0) = 4# : b(1) = 5# : b(2) = 6#
    Dim va As Variant : va = a
    Dim vb As Variant : vb = b

    Debug.Print "Dot(a,b) = " & nimDot(va, vb)   ' 32.0
End Sub

' ---------------------------------------------------------------------------
' 2-D grid helpers
' ---------------------------------------------------------------------------
Sub Demo_Transpose()
    nimvbaInit

    ' Read a 2×3 block from the sheet (must contain numbers)
    Dim grid As Variant
    grid = Range("A1:C2").Value     ' 2 rows × 3 cols

    Dim transposed As Variant
    transposed = nimTranspose(grid)
    Range("E1:F3").Value = transposed  ' 3 rows × 2 cols
End Sub

Sub Demo_MatMul()
    nimvbaInit

    ' Multiply two matrices stored in named ranges
    Dim a As Variant : a = Range("MatA").Value  ' m×k
    Dim b As Variant : b = Range("MatB").Value  ' k×n

    Dim result As Variant
    result = nimMatMul(a, b)

    ' Write result to sheet
    Dim rows As Long : rows = UBound(result, 1)
    Dim cols As Long : cols = UBound(result, 2)
    Range("C1").Resize(rows, cols).Value = result
End Sub
