Public Sub HostCheck_Run()
#If Win64 Then
    Dim rows As Variant, row As Variant, detail As String, outcome As String
    Dim report As String, fs As Object, stream As Object
    Dim written As Long, failed As Long

    rows = Array("SelfCheck", "Number", "Text", "List", "Table", "Cell", _
                 "WriteBack", "Sub", "Default", "Error", "Unload", "Reload")
    For Each row In rows
        If CStr(row) = "Reload" And outcome <> "PASS" Then
            outcome = "NOT RUN"
            detail = "Unload did not pass"
        Else
            detail = hcProbe(CStr(row), outcome)
        End If
        If CStr(row) = "SelfCheck" Then
            report = hcReportPath(detail)
            Set fs = CreateObject("Scripting.FileSystemObject")
            Set stream = fs.CreateTextFile(report, True, True)
            stream.WriteLine "Row" & vbTab & "Result" & vbTab & "Detail"
            stream.Close
        End If
        detail = Replace(Replace(Replace(detail, vbCr, " "), vbLf, " "), vbTab, " ")
        Set stream = fs.OpenTextFile(report, 8, False, -1) ' Append Unicode.
        stream.WriteLine row & vbTab & outcome & vbTab & detail
        stream.Close
        written = written + 1
        If outcome = "FAIL" Then failed = failed + 1
    Next row
    MsgBox written & " rows written, " & failed & " failed." & vbCrLf & report
#Else
    Dim detail As Variant
    detail = HostCheck_SelfCheck()
#End If
End Sub

#If Win64 Then
Private Function hcReportPath(ByVal detail As String) As String
    Dim dllName As String, path As String, handle As LongPtr, length As Long
    dllName = "HostCheck.dll"
    handle = GetModuleHandleW(StrPtr(dllName))
    ' Bind only loads paths shorter than 260 characters.
    path = String$(260, vbNullChar)
    If handle <> 0 Then length = GetModuleFileNameW(handle, StrPtr(path), Len(path))
    If length = 0 Then
        Err.Raise 20001, "HostCheck", "Cannot write HostCheck-results.txt beside the DLL. " & detail
    End If
    hcReportPath = Left$(path, InStrRev(path, "\", length)) & "HostCheck-results.txt"
End Function

Private Function hcProbe(ByVal row As String, ByRef outcome As String) As String
    Dim value As Variant, written As Long, passed As Boolean
    Dim errorNumber As Long, errorText As String

    outcome = "FAIL"
    On Error GoTo Failed
    Select Case row
        Case "SelfCheck"
            hcProbe = HostCheck_SelfCheck()
            passed = hcProbe Like "ok, nimvba ?*"
        Case "Number", "Reload"
            value = hcNumber(3, 4)
            hcProbe = CStr(value)
            passed = (value = 7)
        Case "Text"
            hcProbe = hcText()
            passed = (hcProbe = "hello, J" & ChrW(246) & "rg")
        Case "List"
            value = Array(1#, 2#)
            value = hcList(value)
            hcProbe = CStr(value(1)) & ", " & CStr(value(2))
            passed = (LBound(value) = 1 And UBound(value) = 2 _
                      And value(1) = 2 And value(2) = 4)
        Case "Table"
            value = hcTable()
            hcProbe = CStr(value(1, 1)) & ", " & CStr(value(1, 2)) & "; " & _
                              CStr(value(2, 1)) & ", " & CStr(value(2, 2))
            passed = (LBound(value, 1) = 1 And UBound(value, 1) = 2 _
                      And LBound(value, 2) = 1 And UBound(value, 2) = 2 _
                      And value(1, 1) = 1 And value(1, 2) = 2 And value(2, 1) = 3 And value(2, 2) = 4)
        Case "Cell"
            value = False
            value = hcCell(value)
            hcProbe = CStr(value)
            passed = (VarType(value) = vbBoolean And value = True)
        Case "WriteBack"
            value = 4#
            written = hcWriteBack(value)
            hcProbe = CStr(written) & ", wrote " & CStr(value)
            passed = (written = 9 And value = 9)
        Case "Sub"
            hcSub
            hcProbe = "called"
            passed = True
        Case "Default"
            value = hcDefault(5)
            hcProbe = CStr(value)
            passed = (value = 10)
        Case "Error"
            hcError
            hcProbe = "Expected error 20003"
        Case "Unload"
            HostCheck_Unload
            hcProbe = "unloaded"
            passed = True
    End Select
    If passed Then outcome = "PASS"
    Exit Function

Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    hcProbe = CStr(errorNumber) & ": " & errorText
    If row = "Error" And errorNumber = 20003 And _
        errorText = "hcError: HostCheck raised on purpose" Then outcome = "PASS"
End Function
#End If
