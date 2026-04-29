Attribute VB_Name = "Basic_Usage"
' =============================================================================
' Basic_Usage.bas — Hand-written VBA usage examples for NimBasic.dll
'
' SETUP
' -----
' 1. Compile NimBasic.dll on Windows:
'      nim c --app:lib --noMain --gc:orc -d:release -o:NimBasic.dll basic.nim
' 2. In your Excel workbook open the VBA editor (Alt+F11).
' 3. Import Basic.bas  (File > Import File…) — auto-generated Declare stmts.
' 4. Import this file  (File > Import File…) — demo Subs you can run.
' 5. Call nimvbaInit() once before any other Nim function (done in each Sub).
' =============================================================================

Option Explicit

' ---------------------------------------------------------------------------
' Arithmetic & scalar functions
' ---------------------------------------------------------------------------
Sub Demo_Scalars()
    nimvbaInit

    ' Integer arithmetic
    Debug.Print "3 + 4 = " & nimAdd(3, 4)           ' 7
    Debug.Print "10 - 3 = " & nimSubtract(10, 3)    ' 7
    Debug.Print "6 * 7 = " & nimMultiply(6, 7)      ' 42
    Debug.Print "10 / 4 = " & nimDivide(10#, 4#)    ' 2.5
    Debug.Print "10 / 0 = " & nimDivide(10#, 0#)    ' 0.0  (safe divide)

    ' Comparison helpers
    Debug.Print "Max(3,7) = " & nimMax(3, 7)         ' 7
    Debug.Print "Min(3,7) = " & nimMin(3, 7)         ' 3
    Debug.Print "IsPositive(-1) = " & nimIsPositive(-1) ' 0 (False)
End Sub

Sub Demo_FuncKeyword()
    nimvbaInit

    ' func and proc are identical at the DLL boundary
    Debug.Print "Square(9) = " & nimSquare(9#)       ' 81.0
    Debug.Print "Clamp(15,0,10) = " & nimClamp(15#, 0#, 10#)  ' 10.0
    Debug.Print "Clamp(-5,0,10) = " & nimClamp(-5#, 0#, 10#)  '  0.0
    Debug.Print "Clamp(5,0,10) = " & nimClamp(5#, 0#, 10#)    '  5.0
End Sub

' ---------------------------------------------------------------------------
' 1-D array functions  (VBA Variant arrays ↔ Nim seq[float64])
' ---------------------------------------------------------------------------
Sub Demo_1DArrays()
    nimvbaInit

    ' Build a 1-D Variant array in VBA
    Dim arr(0 To 4) As Double
    arr(0) = 1# : arr(1) = 2# : arr(2) = 3# : arr(3) = 4# : arr(4) = 5#
    Dim v As Variant
    v = arr

    Debug.Print "Sum  = " & nimSumArray(v)    ' 15.0
    Debug.Print "Mean = " & nimMean(v)         ' 3.0

    ' Scale every element × 2 — result goes straight into a Range
    Dim scaled As Variant
    scaled = nimScaleArray(v, 2#)
    Range("A1").Resize(1, 5).Value = scaled   ' 2, 4, 6, 8, 10
End Sub

' ---------------------------------------------------------------------------
' 2-D range/grid functions  (VBA Variant 2-D arrays ↔ Nim seq[seq[float64]])
' ---------------------------------------------------------------------------
Sub Demo_2DRange()
    nimvbaInit

    ' Read an existing block from the sheet
    Dim grid As Variant
    grid = Range("A1:D5").Value             ' must be filled with numbers

    ' Double every cell in Nim and write to another block
    Dim doubled As Variant
    doubled = nimDoubleRange(grid)
    Range("F1:I5").Value = doubled
End Sub

' ---------------------------------------------------------------------------
' Variant / type-dispatch functions
' ---------------------------------------------------------------------------
Sub Demo_DescribeVariant()
    nimvbaInit

    ' Pass different VBA types — Nim uses varKind() to dispatch
    Debug.Print nimDescribeVariant(True)        ' "Boolean: True"
    Debug.Print nimDescribeVariant(42&)          ' "Long: 42"
    Debug.Print nimDescribeVariant(3.14)         ' "Double: 3.14"
    Debug.Print nimDescribeVariant("hello")      ' "String: hello"
    Debug.Print nimDescribeVariant(CByte(255))   ' "Byte: 255"

    ' Pass an array
    Dim arr(0 To 2) As Double
    arr(0) = 1# : arr(1) = 2# : arr(2) = 3#
    Dim v As Variant : v = arr
    Debug.Print nimDescribeVariant(v)            ' "Array(3 Double elements)"
End Sub

Sub Demo_DoubleAny()
    nimvbaInit

    ' nimDoubleAny preserves the original VBA type
    Debug.Print nimDoubleAny(5&)        ' Long   10
    Debug.Print nimDoubleAny(2.5)       ' Double  5.0
    Debug.Print nimDoubleAny("Hi")      ' String "HiHi"

    ' Doubles each element of a 1-D array
    Dim arr(0 To 2) As Double
    arr(0) = 1# : arr(1) = 2# : arr(2) = 3#
    Dim v As Variant : v = arr
    Dim result As Variant
    result = nimDoubleAny(v)
    Range("A1").Resize(1, 3).Value = result   ' 2, 4, 6
End Sub

' ---------------------------------------------------------------------------
' Arrays built entirely in Nim and returned to VBA
' ---------------------------------------------------------------------------
Sub Demo_ArrayFromNim()
    nimvbaInit

    ' Nim builds the array, VBA just receives it
    Dim v As Variant
    v = nimArrayFromNim(5)
    Range("A1").Resize(1, 5).Value = v   ' 1.1, 2.2, 3.3, 4.4, 5.5
End Sub

Sub Demo_Grid3x3()
    nimvbaInit

    ' No inputs — Nim returns a 3×3 multiplication table
    Dim v As Variant
    v = nimGrid3x3()
    Range("A1:C3").Value = v
    ' A1=1, B1=2, C1=3
    ' A2=4, B2=5, C2=6
    ' A3=7, B3=8, C3=9
End Sub

' ---------------------------------------------------------------------------
' Struct / ptr example  (UDT passed by pointer)
' ---------------------------------------------------------------------------
Sub Demo_Struct()
    nimvbaInit

    ' VBA cannot directly pass a UDT to a Nim proc that expects ptr Rectangle,
    ' but you can work with the return value of nimMakeRect if you first store
    ' it in a Long array and pass a pointer.  The simpler idiom used here is to
    ' call the area/perimeter helpers with hard-coded values:

    ' Alternatively — define the same Type in VBA:
    '   Type Rectangle
    '       width  As Long
    '       height As Long
    '   End Type
    ' Then pass ByRef:  Declare Function nimRectArea Lib "…" (r As Rectangle) As Long

    Debug.Print "Use Basic.bas Declare statements and a matching VBA Type declaration."
    Debug.Print "See examples/basic/README.md for the full struct walkthrough."
End Sub

' ---------------------------------------------------------------------------
' All-in-one smoke test  (run this first to verify the DLL loads correctly)
' ---------------------------------------------------------------------------
Sub RunAllDemos()
    nimvbaInit
    Demo_Scalars
    Demo_FuncKeyword
    Demo_1DArrays
    Demo_DescribeVariant
    Demo_DoubleAny
    Demo_ArrayFromNim
    Demo_Grid3x3
    MsgBox "All demos completed — check the Immediate Window (Ctrl+G) for output."
End Sub
