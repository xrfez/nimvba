Attribute VB_Name = "CheckLibBroken"
' Hand-written: one call of each kind the checker reports.
Option Explicit

Public Sub Broken()
    Dim n As Long: n = addInts(1, _
        2, 3)
    CheckLib.nope 1
    CheckLib_Reset
    twice 2
    n = mix(1, 2, 3)
    If n = 0 Then negate n, n Else negate n, n, n
    n = addInts(1, 2)
End Sub
