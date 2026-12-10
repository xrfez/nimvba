Attribute VB_Name = "CheckLibDemo"
' Hand-written: calls the generated CheckLib module the ways a workbook does.
Option Explicit

Private Type Pair
    touch As Long
End Type

Private CheckLib_Last As Variant

Public Sub Demo()
    Dim t As Variant, n As Long, s As String, p As Pair, o As Object
    Dim CheckLib_Count As Long
    s = greet("Joerg")
    s = CheckLib.greet("x")
    n = addInts(1, _
        2)
    Debug.Print mix(1, 2, 0.5, 3), mix(1, 2, 0.5, 3, 0.25)
    Debug.Print "addInts(1, 2, 3) in a string is not a call" ' addInts(1, 2, 3, 4) in a comment
    If isOn(True) Then touch
    Call touch
    CheckLib.touch
    t = doubleTable()
    t = echoCell(Array(1, "a")): Debug.Print describe(t)
    negate t
    CheckLib_Put Range("A1"), t
    Call CheckLib_Put(Range("A1"), t)
    CheckLib_Put (Range("A1")), t
    Debug.Print CheckLib_SelfCheck
    CheckLib_Unload
    p.touch = 1
    CheckLib_Last = t
    CheckLib_Count = 1
    o.greet 1, 2
    With Application
        .Run "greet", 1, 2
    End With
End Sub

Private Sub Show(ByVal greet As String)
    Debug.Print greet
End Sub
