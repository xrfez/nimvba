Attribute VB_Name = "VM_Checks"
Option Explicit

Private Const AwaitingCheck As String = "Awaiting check."

Private Type CheckReport
    cells(1 To 9, 1 To 3) As Variant
    table As Range
    writeError As String
End Type

' Completed rows survive a handled interruption. Skipped rows carry its reason.
' Run from the acceptance workbook. Copy the selected Example!A1:C9 after it finishes.
Public Sub RunAllChecks()
    Dim report As CheckReport
    Dim row As Long, details As String

    report.cells(1, 1) = "Test"
    report.cells(1, 2) = "Result"
    report.cells(1, 3) = "Details"
    report.cells(2, 1) = "Excel"
    report.cells(3, 1) = "Basic DLL"
    report.cells(4, 1) = "Worksheet writer"
    report.cells(5, 1) = "Mixed scalar"
    report.cells(6, 1) = "Mixed row (1 x 4)"
    report.cells(7, 1) = "Mixed column (4 x 1)"
    report.cells(8, 1) = "Mixed rectangle (2 x 5)"
    report.cells(9, 1) = "Worksheet DLL cleanup"

    For row = 2 To 9
        report.cells(row, 2) = "NOT RUN"
        report.cells(row, 3) = AwaitingCheck
    Next row

    On Error GoTo ChecksFailed
    PublishReport report
    If report.table Is Nothing Then
        details = "Could not write Example!A1:C9 | " & report.writeError
        GoTo MarkPending
    End If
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
    GoTo CompleteChecks

MarkPending:
    For row = 2 To 8
        If report.cells(row, 2) = "NOT RUN" And report.cells(row, 3) = AwaitingCheck Then
            report.cells(row, 3) = SingleLine(details)
        End If
    Next row
    PublishReport report

CompleteChecks:
    On Error GoTo CleanupFailed
    Worksheet_Usage.FinishWorksheetChecks
    On Error GoTo 0
    SaveResult report, 9, "PASS", "Worksheet finalizer returned without error."

SelectReport:
    On Error GoTo 0
    If Len(report.writeError) > 0 Then
        MsgBox "Could not write Example!A1:C9 | " & report.writeError & vbCrLf & _
            "Worksheet DLL cleanup: " & report.cells(9, 2) & " | " & report.cells(9, 3), _
            vbCritical, "VM checks"
    End If
    If Not report.table Is Nothing Then Application.Goto report.table
    Exit Sub

ChecksFailed:
    details = "Checks interrupted | " & ErrorDetails(Err.Number, Err.Description)
    Resume MarkPending

CleanupFailed:
    SaveResult report, 9, "FAIL", ErrorDetails(Err.Number, Err.Description)
    Resume SelectReport
End Sub

Private Sub CheckExcel(ByRef report As CheckReport)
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

Private Sub CheckBasic(ByVal main As Worksheet, ByRef report As CheckReport)
    Dim sum As Variant, path As Variant
    Dim sumText As String, pathText As String, statusText As String, result As String
    Dim expectedPath As String, details As String, callError As String
    On Error GoTo Failed
    main.Range("C11:C13").ClearContents
    On Error GoTo CallFailed
    Basic_Movable.RunExample

ReadOutputs:
    On Error GoTo Failed
    sum = main.Range("C11").Value2
    path = main.Range("C12").Value2
    sumText = CStr(sum)
    pathText = CStr(path)
    statusText = CStr(main.Range("C13").Value2)
    expectedPath = ThisWorkbook.Path & Application.PathSeparator & "NimBasic.dll"
    result = "FAIL"
    If VarType(sum) = vbDouble And sumText = "7" And VarType(path) = vbString And _
            Len(Trim$(pathText)) > 0 And statusText = "DLL call completed." And Len(callError) = 0 And _
            StrComp(pathText, expectedPath, vbTextCompare) = 0 Then
        result = "PASS"
    End If
    details = callError & "C11=" & sumText & " (" & TypeName(sum) & ")" & _
        " | C12=" & pathText & " | C13=" & statusText
    If StrComp(pathText, expectedPath, vbTextCompare) <> 0 Then
        details = details & " | Expected DLL: " & expectedPath & " | Reported DLL: " & pathText
    End If
RecordResult:
    On Error GoTo 0
    SaveResult report, 3, result, details
    If report.table Is Nothing Then Exit Sub
    On Error GoTo ClearFailed
    main.Range("C11:C13").ClearContents
    Exit Sub

CallFailed:
    callError = ErrorDetails(Err.Number, Err.Description) & " | "
    Resume ReadOutputs

Failed:
    result = "FAIL"
    details = callError & ErrorDetails(Err.Number, Err.Description)
    Resume RecordResult

ClearFailed:
    SaveResult report, 3, "FAIL", details & " | Clear C11:C13 | " & ErrorDetails(Err.Number, Err.Description)
End Sub

Private Sub CheckWriter(ByRef report As CheckReport)
    On Error GoTo Failed
    Writer_Usage.VerifyWorksheetWriter
    SaveResult report, 4, "PASS", "Native Value2 and zero-row error comparisons passed."
    Exit Sub

Failed:
    SaveResult report, 4, "FAIL", ErrorDetails(Err.Number, Err.Description)
End Sub

Private Sub CheckMixed(ByRef report As CheckReport)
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
    SaveResult report, 8, CStr(report.cells(8, 2)), CStr(report.cells(8, 3)) & " | " & details
End Sub

Private Sub CheckMixedCase(ByVal ws As Worksheet, ByVal caseName As String, _
        ByRef report As CheckReport, ByVal row As Long)
    Dim details As String, passed As Boolean
    passed = MixedRange_Usage.VerifyMixedRangeCase(ws, "DoubleWorksheetNumbers", caseName, details)
    SaveResult report, row, IIf(passed, "PASS", "FAIL"), details
End Sub

Private Sub SaveResult(ByRef report As CheckReport, ByVal row As Long, ByVal result As String, _
        ByVal details As String)
    report.cells(row, 2) = result
    report.cells(row, 3) = SingleLine(details)
    PublishReport report
End Sub

Private Sub PublishReport(ByRef report As CheckReport)
    On Error GoTo WriteFailed
    Set report.table = ThisWorkbook.Worksheets("Example").Range("A1:C9")
    report.table.Value2 = report.cells
    Exit Sub

WriteFailed:
    report.writeError = ErrorDetails(Err.Number, Err.Description)
    Set report.table = Nothing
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
