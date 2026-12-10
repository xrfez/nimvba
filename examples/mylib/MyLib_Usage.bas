Attribute VB_Name = "MyLib_Usage"
Option Explicit

Sub Demo()
    Dim v As Variant
    Debug.Print addInts(3, 4)
    Range("F1:I10").Value2 = scaleBy(Range("A1:D10").Value2, 3)
    MyLib_Put Range("K1"), summarize(Range("A1:D10").Value2)
    Debug.Print greet("J" & ChrW(246) & "rg")
    v = Range("A1:D10").Value2: normalizeRows v: Range("A1:D10").Value2 = v
    Debug.Print greet("")
End Sub
