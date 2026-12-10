Attribute VB_Name = "MyLib_Usage"
Option Explicit

Sub Demo()
    ' Works on the active sheet and overwrites A1:D10, F1:I10 and K1:L2.
    Dim v As Variant
    Range("A1:D10").Value2 = Evaluate("ROW(1:10)+COLUMN(A:D)")
    Debug.Print addInts(3, 4)
    Range("F1:I10").Value2 = scaleBy(Range("A1:D10").Value2, 3)
    MyLib_Put Range("K1"), summarize(Range("A1:D10").Value2)
    Debug.Print greet("J" & ChrW(246) & "rg")
    v = Range("A1:D10").Value2: normalizeRows v: Range("A1:D10").Value2 = v
    On Error Resume Next
    Debug.Print greet("")
    Debug.Print "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
End Sub
