Attribute VB_Name = "VM_Checks"
Option Explicit

' Run from the acceptance workbook. Copy the selected Example!A1:C9 after it finishes.
Public Sub RunAllChecks()
    Dim table As Range, report(1 To 9, 1 To 3) As Variant
    Dim row As Long, details As String

    report(1, 1) = "Test"
    report(1, 2) = "Result"
    report(1, 3) = "Details"
    report(2, 1) = "Excel"
    report(3, 1) = "Basic DLL"
    report(4, 1) = "Worksheet writer"
    report(5, 1) = "Mixed scalar"
    report(6, 1) = "Mixed row (1 x 4)"
    report(7, 1) = "Mixed column (4 x 1)"
    report(8, 1) = "Mixed rectangle (2 x 5)"
    report(9, 1) = "Worksheet DLL cleanup"

    For row = 2 To 9
        report(row, 2) = "NOT RUN"
        report(row, 3) = "Awaiting check."
    Next row

    On Error GoTo ChecksFailed
    PublishReport report
    CheckExcel report
#If Win64 Then
    CheckBasic ThisWorkbook.Worksheets("Example"), report
    CheckWriter report
    CheckMixed report
#Else
    For row = 3 To 8
        SaveResult report, row, "NOT RUN", "Requires 64-bit Windows Excel."
    Next row
#End If

CompleteChecks:
    On Error GoTo CleanupFailed
    Worksheet_Usage.FinishWorksheetChecks
    SaveResult report, 9, "PASS", "Worksheet finalizer returned without error."

SelectReport:
    On Error GoTo 0
    Set table = ThisWorkbook.Worksheets("Example").Range("A1:C9")
    Application.Goto table
    Exit Sub

ChecksFailed:
    details = "Checks interrupted | " & ErrorDetails(Err.Number, Err.Description)
    For row = 2 To 8
        If IsEmpty(report(row, 2)) Then SaveResult report, row, "INCOMPLETE", details
    Next row
    Resume CompleteChecks

CleanupFailed:
    SaveResult report, 9, "FAIL", ErrorDetails(Err.Number, Err.Description)
    Resume SelectReport
End Sub

Private Sub CheckExcel(ByRef report() As Variant)
    Dim details As String
    On Error GoTo Failed
    details = "Version " & Application.Version & " | Build " & Application.Build
#If Win64 Then
    SaveResult report, 2, "PASS", "64-bit Windows Excel | " & details
#Else
    SaveResult report, 2, "FAIL", "Requires 64-bit Windows Excel | " & details
#End If
    Exit Sub

Failed:
    SaveResult report, 2, "FAIL", ErrorDetails(Err.Number, Err.Description)
End Sub

Private Sub CheckBasic(ByVal main As Worksheet, ByRef report() As Variant)
    Dim sum As Variant, path As Variant
    Dim sumText As String, pathText As String, statusText As String, result As String
    Dim expectedPath As String, details As String
    On Error GoTo Failed
    main.Range("C11:C13").ClearContents
    Basic_Movable.RunExample

    sum = main.Range("C11").Value2
    path = main.Range("C12").Value2
    sumText = CStr(sum)
    pathText = CStr(path)
    statusText = CStr(main.Range("C13").Value2)
    expectedPath = ThisWorkbook.Path & Application.PathSeparator & "NimBasic.dll"
    result = "FAIL"
    If VarType(sum) = vbDouble And sumText = "7" And VarType(path) = vbString And _
            Len(Trim$(pathText)) > 0 And statusText = "DLL call completed." And _
            StrComp(pathText, expectedPath, vbTextCompare) = 0 Then
        result = "PASS"
    End If
    details = "C11=" & sumText & " (" & TypeName(sum) & ")" & _
        " | C12=" & pathText & " | C13=" & statusText
    If StrComp(pathText, expectedPath, vbTextCompare) <> 0 Then
        details = details & " | Expected DLL: " & expectedPath & " | Reported DLL: " & pathText
    End If
    SaveResult report, 3, result, details
    Exit Sub

Failed:
    SaveResult report, 3, "FAIL", ErrorDetails(Err.Number, Err.Description)
End Sub

Private Sub CheckWriter(ByRef report() As Variant)
    On Error GoTo Failed
    Writer_Usage.VerifyWorksheetWriter
    SaveResult report, 4, "PASS", "Native Value2 and zero-row error comparisons passed."
    Exit Sub

Failed:
    SaveResult report, 4, "FAIL", ErrorDetails(Err.Number, Err.Description)
End Sub

Private Sub CheckMixed(ByRef report() As Variant)
    Dim scratch As Workbook, ws As Worksheet, row As Long, details As String
    On Error GoTo SetupFailed
    Set scratch = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = scratch.Worksheets(1)
    On Error GoTo 0

    CheckMixedCase ws, "Scalar", report, 5
    CheckMixedCase ws, "1 x 4", report, 6
    CheckMixedCase ws, "4 x 1", report, 7
    CheckMixedCase ws, "2 x 5", report, 8

CloseScratch:
    On Error GoTo CloseFailed
    If Not scratch Is Nothing Then scratch.Close SaveChanges:=False
    Exit Sub

SetupFailed:
    details = "Create mixed scratch sheet | " & ErrorDetails(Err.Number, Err.Description)
    For row = 5 To 8
        SaveResult report, row, "NOT RUN", details
    Next row
    Resume CloseScratch

CloseFailed:
    details = "Close mixed scratch workbook | " & ErrorDetails(Err.Number, Err.Description)
    SaveResult report, 8, CStr(report(8, 2)), CStr(report(8, 3)) & " | " & details
End Sub

Private Sub CheckMixedCase(ByVal ws As Worksheet, ByVal caseName As String, _
        ByRef report() As Variant, ByVal row As Long)
    Dim details As String, passed As Boolean
    passed = MixedRange_Usage.VerifyMixedRangeCase(ws, "DoubleWorksheetNumbers", caseName, details)
    SaveResult report, row, IIf(passed, "PASS", "FAIL"), details
End Sub

Private Sub SaveResult(ByRef report() As Variant, ByVal row As Long, ByVal result As String, _
        ByVal details As String)
    report(row, 2) = result
    report(row, 3) = SingleLine(details)
    PublishReport report
End Sub

Private Sub PublishReport(ByRef report() As Variant)
    Dim table As Range
    Set table = ThisWorkbook.Worksheets("Example").Range("A1:C9")
    table.NumberFormat = "@"
    table.Value2 = report
End Sub

Private Function ErrorDetails(ByVal number As Long, ByVal description As String) As String
    ErrorDetails = "Error " & number & ": " & description
End Function

Private Function SingleLine(ByVal text As String) As String
    text = Replace(text, vbCrLf, " ")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    SingleLine = Replace(text, vbTab, " ")
End Function
