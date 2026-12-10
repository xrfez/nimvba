Attribute VB_Name = "ProbeChecks"
Option Explicit

' Set False to skip the 200000 x 96 timing rows.
Public Const RunLargeTiming As Boolean = True

Private Const ResultName As String = "ProbeResults"
Private Const ProbeDll As String = "NimProbe.dll"
Private Const MissingDll As String = "NimProbeMissing.dll"
Private Const WrongDll As String = "NimProbe32.dll"
Private Const NextDll As String = "NimProbeNext.dll"
Private Const BackupDll As String = "NimProbe.original.dll"
Private Const ProbeStatusFail As Long = 2

Private report As Worksheet
Private rowCount As Long
Private writeFailure As String
Private dllPath As String

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
Private Declare PtrSafe Function SetDllDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function probePing Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeText Lib "NimProbe.dll" (ByVal text As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeTextOut Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeVariant Lib "NimProbe.dll" (ByRef value As Variant, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeScale Lib "NimProbe.dll" (ByVal x As Double, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeDoubleGrid Lib "NimProbe.dll" (ByVal rows As Long, ByVal cols As Long, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeVariantGrid Lib "NimProbe.dll" (ByVal rows As Long, ByVal cols As Long, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeInt64 Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeSpecial Lib "NimProbe.dll" (ByVal kind As Long, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeEchoDoubles Lib "NimProbe.dll" (ByRef values As Variant, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeFail Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeMissingExport Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probePingMissing Lib "NimProbeMissing.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probePing32 Lib "NimProbe32.dll" Alias "probePing" (ByRef result As Variant) As Long

Public Sub RunProbes()
    Dim updating As Boolean
    Dim reason As String
    updating = Application.ScreenUpdating
    writeFailure = ""
    On Error GoTo Boom
    Set report = Nothing
    Set report = ResultSheet()
    Application.ScreenUpdating = False
    dllPath = ThisWorkbook.Path & "\" & ProbeDll
    StartTable
    GroupA
    GroupB
    GroupC
    GroupD
    PrepareScratch
    GroupE
    GroupF
    GroupG
    GroupH
    GroupI
    Application.ScreenUpdating = updating
    GroupJ
    Note "runner", "ok", "every group returned"
    NotRun "", "its group returned without writing it"
    ShowReport
    ReportWriteFailure
    Exit Sub
Boom:
    reason = ErrorText()
    Resume Stopped
Stopped:
    On Error Resume Next
    NotRun "", "runner stopped: " & reason
    Note "runner", reason, "unhandled in RunProbes"
    Application.ScreenUpdating = updating
    ShowReport
    ReportWriteFailure
End Sub

' The table's own sheet of this workbook, never the sheet that happens to be active.
Private Function ResultSheet() As Worksheet
    Dim sheet As Worksheet
    For Each sheet In ThisWorkbook.Worksheets
        If sheet.Name = ResultName Then
            Set ResultSheet = sheet
            Exit Function
        End If
    Next sheet
    Set sheet = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
    sheet.Name = ResultName
    Set ResultSheet = sheet
End Function

Private Sub ShowReport()
    On Error Resume Next
    ThisWorkbook.Activate
    report.Activate
End Sub

' Every row the table can hold. Each is written as NOT RUN before any probe.
Private Function RowNames() As String
    Dim names As String
    names = "A excel-version|A excel-bitness|A workbook-path|A workbook-fullname|"
    names = names & "A dll-at-path|A web-address|A onedrive|A onedrive-commercial|"
    names = names & "A onedrive-consumer|A dll-found|A dll-ambiguous|"
    names = names & "B load-absolute|B bare-declare|B missing-dll|B missing-export|B wrong-bitness|"
    names = names & "C result-byref|C local-variant|"
    names = names & "D text-hello|D text-jorg|D text-surrogate|D text-nul|D text-empty|"
    names = names & "D text-null|D text-out|"
    names = names & "E scratch|E value2-cell|E value2-row|E value2-column|E value2-rect|"
    names = names & "E double-1d|E double-2d|E variant-holds-double|E array-function|"
    names = names & "E empty|E range-object|E error-value|E error-value2|E date-value|"
    names = names & "E date-value2|E currency-value|E currency-value2|"
    names = names & "F double-grid|F variant-grid|F int64|F nan|F inf|F neginf|"
    names = names & "F zero-row-resize|F zero-row-assign|"
    names = names & "G raise-20003|"
    names = names & "H udf-range|H udf-raise|H udf-array|H udf-int64|H udf-nan|H udf-10000|"
    names = names & "I byref-result|I local-assign|I range-value2|"
    names = names & "J about-to-unload|J after-unload|J backup|J swap|J call-after-swap|"
    names = names & "runner"
    RowNames = names
End Function

Private Sub StartTable()
    Dim names() As String
    Dim i As Long
    report.Range("A1:C400").ClearContents
    report.Range("A1:C400").NumberFormat = "@"
    report.Range("A1").Value = "Probe"
    report.Range("B1").Value = "Result"
    report.Range("C1").Value = "Detail"
    names = Split(RowNames(), "|")
    rowCount = 1
    For i = LBound(names) To UBound(names)
        rowCount = rowCount + 1
        report.Cells(rowCount, 1).Value = names(i)
        report.Cells(rowCount, 2).Value = "NOT RUN"
        report.Cells(rowCount, 3).Value = "not reached"
    Next i
End Sub

Private Function RowOf(ByVal probe As String) As Long
    Dim i As Long
    For i = 2 To rowCount
        If report.Cells(i, 1).Value = probe Then
            RowOf = i
            Exit Function
        End If
    Next i
    rowCount = rowCount + 1
    report.Cells(rowCount, 1).Value = probe
    RowOf = rowCount
End Function

Private Sub Note(ByVal probe As String, ByVal result As String, ByVal detail As String)
    Dim i As Long
    On Error Resume Next
    i = RowOf(probe)
    report.Cells(i, 2).Value = result
    report.Cells(i, 3).Value = detail
    If Err.Number <> 0 Then writeFailure = probe & ": " & Err.Description
End Sub

' Give the reason to every row that has not run and whose name starts with prefix.
Private Sub NotRun(ByVal prefix As String, ByVal reason As String)
    Dim i As Long
    On Error Resume Next
    For i = 2 To rowCount
        If report.Cells(i, 3).Value = "not reached" Then
            If Left$(report.Cells(i, 1).Value, Len(prefix)) = prefix Then
                report.Cells(i, 3).Value = reason
            End If
        End If
    Next i
End Sub

Private Sub ReportWriteFailure()
    If Len(writeFailure) > 0 Then
        MsgBox "The probe table could not be written: " & writeFailure, vbCritical
    End If
End Sub

Private Function ErrorText() As String
    ErrorText = "ERROR " & Err.Number & " " & Err.Description
End Function

Private Function SecondsSince(ByVal start As Double) As Double
    SecondsSince = Timer - start
    If SecondsSince < 0 Then SecondsSince = SecondsSince + 86400
End Function

Private Function FileExists(ByVal path As String) As Boolean
    Dim attributes As Long
    If Len(path) = 0 Then Exit Function
    attributes = GetFileAttributesW(StrPtr(path))
    If attributes = -1 Then Exit Function
    FileExists = ((attributes And vbDirectory) = 0)
End Function

Private Function IsWebAddress(ByVal path As String) As Boolean
    IsWebAddress = (LCase$(path) Like "http://*") Or (LCase$(path) Like "https://*")
End Function

Private Function HexByte(ByVal text As String, ByVal at As Long) As Long
    HexByte = -1
    If Mid$(text, at, 1) <> "%" Then Exit Function
    If Not (Mid$(text, at + 1, 2) Like "[0-9A-Fa-f][0-9A-Fa-f]") Then Exit Function
    HexByte = CLng("&H" & Mid$(text, at + 1, 2))
End Function

' %XX escapes are UTF-8 bytes. Anything else passes through.
Private Function UrlDecode(ByVal text As String) As String
    Dim i As Long
    Dim first As Long
    Dim nextByte As Long
    Dim code As Long
    Dim more As Long
    Dim decoded As String
    i = 1
    Do While i <= Len(text)
        first = HexByte(text, i)
        If first < 0 Then
            decoded = decoded & Mid$(text, i, 1)
            i = i + 1
        Else
            i = i + 3
            If first >= &HF0 Then
                code = first And &H7
                more = 3
            ElseIf first >= &HE0 Then
                code = first And &HF
                more = 2
            ElseIf first >= &HC0 Then
                code = first And &H1F
                more = 1
            Else
                code = first
                more = 0
            End If
            Do While more > 0
                nextByte = HexByte(text, i)
                If nextByte < 0 Then Exit Do
                code = code * 64 + (nextByte And &H3F)
                i = i + 3
                more = more - 1
            Loop
            If code < &H10000 Then
                decoded = decoded & ChrW(code)
            Else
                code = code - &H10000
                decoded = decoded & ChrW(&HD800& + code \ &H400) & ChrW(&HDC00& + (code And &H3FF))
            End If
        End If
    Loop
    UrlDecode = decoded
End Function

' The decoded folder names of a web address, without scheme and host, joined by "\".
Private Function WebFolders(ByVal address As String) As String
    Dim parts() As String
    Dim i As Long
    Dim folders As String
    parts = Split(Mid$(address, InStr(address, "://") + 3), "/")
    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 Then
            If Len(folders) > 0 Then folders = folders & "\"
            folders = folders & UrlDecode(parts(i))
        End If
    Next i
    WebFolders = folders
End Function

' The last count folders, then the DLL name, below root.
Private Function Candidate(ByVal root As String, ByRef folders() As String, _
        ByVal count As Long) As String
    Dim i As Long
    Dim joined As String
    joined = root
    If Right$(joined, 1) <> "\" Then joined = joined & "\"
    For i = UBound(folders) - count + 1 To UBound(folders)
        joined = joined & folders(i) & "\"
    Next i
    Candidate = joined & ProbeDll
End Function

' Try every tail of the web address under every OneDrive root, longest first.
Private Sub LocateDll()
    Dim variables() As String
    Dim roots(0 To 2) As String
    Dim best(0 To 2) As String
    Dim details(0 To 2) As String
    Dim skipped(0 To 2) As Boolean
    Dim folders() As String
    Dim address As String
    Dim tail As String
    Dim at As String
    Dim first As String
    Dim found As String
    Dim clash As String
    Dim count As Long
    Dim foundCount As Long
    Dim i As Long
    Dim j As Long
    Dim web As Boolean
    variables = Split("OneDrive|OneDriveCommercial|OneDriveConsumer", "|")
    address = ThisWorkbook.Path
    web = IsWebAddress(address)
    For i = 0 To 2
        roots(i) = Environ(variables(i))
        If Right$(roots(i), 1) = "\" Then roots(i) = Left$(roots(i), Len(roots(i)) - 1)
        skipped(i) = (Len(roots(i)) = 0)
        For j = 0 To i - 1
            If LCase$(roots(i)) = LCase$(roots(j)) Then skipped(i) = True
        Next j
    Next i
    If web Then
        tail = WebFolders(address)
        folders = Split(tail, "\")
        Note "A web-address", "yes", "address=" & address & "; folders=" & tail
        For count = UBound(folders) + 1 To 0 Step -1
            first = ""
            For i = 0 To 2
                If Not skipped(i) Then
                    at = Candidate(roots(i), folders, count)
                    If FileExists(at) Then
                        If Len(best(i)) = 0 Then best(i) = at
                        If Len(first) = 0 Then
                            first = at
                        ElseIf LCase$(first) <> LCase$(at) And Len(clash) = 0 Then
                            clash = "tail of " & CStr(count) & " folders: " & first & " and " & at
                        End If
                    End If
                End If
            Next i
            If Len(found) = 0 And Len(first) > 0 Then
                found = first
                foundCount = count
            End If
        Next count
    Else
        Note "A web-address", "no", "address=" & address & "; OneDrive folders are not searched"
    End If
    For i = 0 To 2
        at = "none"
        If Len(best(i)) > 0 Then at = best(i)
        If Not web Then at = "not searched"
        If skipped(i) And Len(roots(i)) > 0 Then at = "same root as above"
        details(i) = variables(i) & "; candidate=" & at
        If Len(roots(i)) = 0 Then roots(i) = "(empty)"
    Next i
    Note "A onedrive", roots(0), details(0)
    Note "A onedrive-commercial", roots(1), details(1)
    Note "A onedrive-consumer", roots(2), details(2)
    If Len(found) > 0 Then
        dllPath = found
        Note "A dll-found", "found", "tail of " & CStr(foundCount) & " folders: " & found
    ElseIf web Then
        Note "A dll-found", "none", "no candidate exists; the rows below use " & dllPath
    Else
        Note "A dll-found", ExistsText(dllPath), "beside the workbook: " & dllPath
    End If
    Note "A dll-ambiguous", IIf(Len(clash) > 0, "yes", "no"), _
        IIf(Len(clash) > 0, clash, "no two different candidates at one tail length")
End Sub

Private Sub GroupA()
    On Error GoTo Boom
    Dim bits As String
    #If Win64 Then
        bits = "64-bit"
    #Else
        bits = "32-bit"
    #End If
    Note "A excel-version", "ok", "Version=" & CStr(Application.Version) & _
        "; Build=" & CStr(Application.Build) & "; OS=" & Application.OperatingSystem
    Note "A excel-bitness", bits, "VBA Win64 constant says " & bits
    Note "A workbook-path", "ok", "ThisWorkbook.Path=" & ThisWorkbook.Path
    Note "A workbook-fullname", "ok", "ThisWorkbook.FullName=" & ThisWorkbook.FullName
    Note "A dll-at-path", ExistsText(ThisWorkbook.Path & "\" & ProbeDll), _
        "direct join of ThisWorkbook.Path and NimProbe.dll"
    LocateDll
    Exit Sub
Boom:
    NotRun "A ", "group A raised: " & ErrorText()
End Sub

Private Function ExistsText(ByVal path As String) As String
    If Len(path) = 0 Then
        ExistsText = "no-path"
    ElseIf FileExists(path) Then
        ExistsText = "exists"
    Else
        ExistsText = "missing"
    End If
End Function

Private Sub GroupB()
    ProbeLoad
    ProbeBare
    ProbeMissingDll
    ProbeAbsentExport
    ProbeWrongBitness
End Sub

' The folder of a file, with its last separator.
Private Function FolderOf(ByVal path As String) As String
    FolderOf = Left$(path, InStrRev(path, "\"))
End Function

' A Declare takes no full path, so the folder joins the DLL search for this one call.
Private Sub ProbeWrongBitness()
    Dim slot As Variant
    Dim status As Long
    Dim folder As String
    Dim path As String
    Dim handle As LongPtr
    Dim loadError As Long
    Dim loaded As String
    On Error GoTo Boom
    folder = FolderOf(dllPath)
    path = folder & WrongDll
    handle = LoadLibraryW(StrPtr(path))
    loadError = Err.LastDllError
    loaded = "file=" & ExistsText(path) & "; LoadLibraryW=" & CStr(handle) & _
        "; LastDllError=" & CStr(loadError)
    SetDllDirectoryW StrPtr(folder)
    status = probePing32(slot)
    Note "B wrong-bitness", "called", "unexpected success status=" & CStr(status) & "; " & loaded
ResetSearch:
    On Error Resume Next
    SetDllDirectoryW 0
    Exit Sub
Boom:
    Note "B wrong-bitness", ErrorText(), "Declare Lib NimProbe32.dll number=" & _
        CStr(Err.Number) & "; text=" & Err.Description & "; " & loaded
    Resume ResetSearch
End Sub

Private Sub ProbeLoad()
    On Error GoTo Boom
    Dim path As String
    Dim handle As LongPtr
    Dim before As LongPtr
    Dim dllErr As Long
    Dim dllName As String
    path = dllPath
    dllName = ProbeDll
    before = GetModuleHandleW(StrPtr(dllName))
    handle = LoadLibraryW(StrPtr(path))
    dllErr = Err.LastDllError
    Note "B load-absolute", IIf(handle <> 0, "ok", "missing"), _
        "path=" & path & "; LoadLibraryW=" & CStr(handle) & _
        "; GetModuleHandleW before=" & CStr(before) & "; LastDllError=" & CStr(dllErr)
    Exit Sub
Boom:
    Note "B load-absolute", ErrorText(), "LoadLibraryW raised"
End Sub

Private Sub ProbeBare()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim before As LongPtr
    Dim after As LongPtr
    Dim dllName As String
    dllName = ProbeDll
    before = GetModuleHandleW(StrPtr(dllName))
    status = probePing(slot)
    after = GetModuleHandleW(StrPtr(dllName))
    Note "B bare-declare", IIf(status = 0, "ok", "bad"), _
        "status=" & CStr(status) & "; result=" & CStr(slot) & _
        "; handleBefore=" & CStr(before) & "; handleAfter=" & CStr(after) & _
        "; same=" & IIf(before <> 0 And before = after, "yes", "no")
    Exit Sub
Boom:
    Note "B bare-declare", ErrorText(), "bare Declare Lib NimProbe.dll raised"
End Sub

Private Sub ProbeMissingDll()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    status = probePingMissing(slot)
    Note "B missing-dll", "called", "unexpected success status=" & CStr(status)
    Exit Sub
Boom:
    Note "B missing-dll", ErrorText(), _
        "Declare Lib NimProbeMissing.dll number=" & CStr(Err.Number) & _
        "; source=" & Err.Source & "; text=" & Err.Description
End Sub

Private Sub ProbeAbsentExport()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    status = probeMissingExport(slot)
    Note "B missing-export", "called", "unexpected success status=" & CStr(status)
    Exit Sub
Boom:
    Note "B missing-export", ErrorText(), _
        "Declare probeMissingExport in NimProbe.dll number=" & CStr(Err.Number) & _
        "; source=" & Err.Source & "; text=" & Err.Description
End Sub

Private Function ScaleOwnResult(ByVal x As Double) As Variant
    Dim status As Long
    status = probeScale(x, ScaleOwnResult)
    If status <> 0 Then Err.Raise 20001, "NimProbe", "probeScale status " & CStr(status)
End Function

Private Function ScaleLocal(ByVal x As Double) As Variant
    Dim status As Long
    Dim local As Variant
    status = probeScale(x, local)
    If status <> 0 Then Err.Raise 20001, "NimProbe", "probeScale status " & CStr(status)
    ScaleLocal = local
End Function

Private Sub GroupC()
    ProbeOwnResult
    ProbeLocalResult
End Sub

Private Sub ProbeOwnResult()
    On Error GoTo Boom
    Dim value As Variant
    value = ScaleOwnResult(21.25)
    Note "C result-byref", CStr(value), _
        "Function passed its own result ByRef to probeScale(21.25); typename=" & TypeName(value)
    Exit Sub
Boom:
    Note "C result-byref", ErrorText(), "own-result ByRef call raised"
End Sub

Private Sub ProbeLocalResult()
    On Error GoTo Boom
    Dim value As Variant
    value = ScaleLocal(21.25)
    Note "C local-variant", CStr(value), _
        "local Variant passed ByRef to probeScale(21.25); typename=" & TypeName(value)
    Exit Sub
Boom:
    Note "C local-variant", ErrorText(), "local Variant call raised"
End Sub

Private Sub GroupD()
    Dim s As String
    s = "hello world"
    ProbeTextRow "D text-hello", s, False
    s = "J" & ChrW(246) & "rg"
    ProbeTextRow "D text-jorg", s, False
    s = ChrW(&HD83D) & ChrW(&HDE80)
    ProbeTextRow "D text-surrogate", s, False
    s = "ab" & Chr(0) & "c"
    ProbeTextRow "D text-nul", s, False
    s = ""
    ProbeTextRow "D text-empty", s, False
    ProbeTextRow "D text-null", s, True
    ProbeTextOutRow
End Sub

Private Sub ProbeTextRow(ByVal probe As String, ByRef s As String, ByVal useNull As Boolean)
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim p As LongPtr
    If useNull Then
        p = StrPtr(vbNullString)
    Else
        p = StrPtr(s)
    End If
    status = probeText(p, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    Note probe, "ok", "vbaLen=" & CStr(Len(s)) & "; strPtr=" & CStr(p) & "; " & CStr(slot)
    Exit Sub
Boom:
    Note probe, ErrorText(), "probeText raised"
End Sub

Private Sub ProbeTextOutRow()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim asText As String
    Dim cellString As String
    Dim fromVariant As Variant
    Dim fromCell As Variant
    Dim cellProbe As Variant
    status = probeTextOut(slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    asText = slot
    status = probeText(StrPtr(asText), fromVariant)
    report.Range("H2").Value = slot
    fromCell = report.Range("H2").Value
    cellString = CStr(fromCell)
    status = probeText(StrPtr(cellString), cellProbe)
    Note "D text-out", "ok", "variant=" & CStr(fromVariant) & _
        "; cellText=" & report.Range("H2").Text & "; cellProbe=" & CStr(cellProbe)
    Exit Sub
Boom:
    Note "D text-out", ErrorText(), "probeTextOut raised"
End Sub

Private Sub PrepareScratch()
    On Error GoTo Boom
    report.Range("H20:J22").ClearContents
    report.Columns("H:N").ColumnWidth = 28
    report.Range("H20").Value2 = 1.25
    report.Range("H21").Value2 = 10
    report.Range("I21").Value2 = 20
    report.Range("J21").Value2 = 30
    report.Range("H22").Value2 = 11
    report.Range("I22").Value2 = 21
    report.Range("J22").Value2 = 31
    report.Range("H30").NumberFormat = "yyyy-mm-dd"
    report.Range("H30").Value = DateSerial(2020, 1, 15)
    report.Range("H31").NumberFormat = "$#,##0.00"
    report.Range("H31").Value = CCur(12.34)
    report.Range("H32").Value = CVErr(xlErrNA)
    Note "E scratch", "ok", "source cells for the rows below are written"
    Exit Sub
Boom:
    Note "E scratch", ErrorText(), "scratch setup raised"
End Sub

Private Sub GroupE()
    Dim a() As Double
    Dim b() As Double
    Dim hold As Variant
    Dim packed As Variant
    Dim emptyV As Variant
    Dim obj As Variant
    Dim v As Variant
    ReDim a(1 To 3)
    a(1) = 1.5
    a(2) = 2.5
    a(3) = 3.5
    ReDim b(1 To 2, 1 To 3)
    b(1, 1) = 9
    hold = b
    packed = Array(1, 2, 3)
    Set obj = report.Range("H20")
    v = report.Range("H20").Value2
    ProbeVarRow "E value2-cell", v
    v = report.Range("H21:J21").Value2
    ProbeVarRow "E value2-row", v
    v = report.Range("H20:H22").Value2
    ProbeVarRow "E value2-column", v
    v = report.Range("H20:J22").Value2
    ProbeVarRow "E value2-rect", v
    ProbeVarRow "E double-1d", a
    ProbeVarRow "E double-2d", b
    ProbeVarRow "E variant-holds-double", hold
    ProbeVarRow "E array-function", packed
    ProbeVarRow "E empty", emptyV
    ProbeVarRow "E range-object", obj
    v = report.Range("H32").Value
    ProbeVarRow "E error-value", v
    v = report.Range("H32").Value2
    ProbeVarRow "E error-value2", v
    v = report.Range("H30").Value
    ProbeVarRow "E date-value", v
    v = report.Range("H30").Value2
    ProbeVarRow "E date-value2", v
    v = report.Range("H31").Value
    ProbeVarRow "E currency-value", v
    v = report.Range("H31").Value2
    ProbeVarRow "E currency-value2", v
End Sub

Private Sub ProbeVarRow(ByVal probe As String, ByRef v As Variant)
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    status = probeVariant(v, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    Note probe, "ok", CStr(slot)
    Exit Sub
Boom:
    Note probe, ErrorText(), "probeVariant raised"
End Sub

Private Sub GroupF()
    ProbeGrid
    ProbeVarGrid
    ProbeInt64Cell
    ProbeSpecialCell 1, "F nan", "H48"
    ProbeSpecialCell 2, "F inf", "H49"
    ProbeSpecialCell 3, "F neginf", "H50"
    ProbeZeroRow
End Sub

Private Sub ProbeGrid()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim dest As Range
    status = probeDoubleGrid(2, 3, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    Set dest = report.Range("H40").Resize(2, 3)
    dest.Value2 = slot
    Note "F double-grid", "ok", "H40=" & CStr(report.Range("H40").Value2) & _
        "; I41=" & CStr(report.Range("I41").Value2) & _
        "; J41=" & CStr(report.Range("J41").Value2)
    Exit Sub
Boom:
    Note "F double-grid", ErrorText(), "assigning VT_R8 grid to Range.Value2 raised"
End Sub

Private Sub ProbeVarGrid()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    status = probeVariantGrid(2, 2, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    report.Range("H44").Resize(2, 2).Value2 = slot
    Note "F variant-grid", "ok", "H44=" & CStr(report.Range("H44").Value2) & _
        "; I44=" & CStr(report.Range("I44").Value2) & _
        "; H45=" & CellText(report.Range("H45")) & _
        "; I45=" & CStr(report.Range("I45").Value2)
    Exit Sub
Boom:
    Note "F variant-grid", ErrorText(), "assigning variant grid to Range.Value2 raised"
End Sub

Private Function CellText(ByVal r As Range) As String
    On Error GoTo Boom
    CellText = r.Text
    Exit Function
Boom:
    CellText = ErrorText()
End Function

Private Sub ProbeInt64Cell()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim described As Variant
    status = probeInt64(slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    status = probeVariant(slot, described)
    report.Range("H47").Value2 = slot
    Note "F int64", "ok", "before=" & CStr(described) & _
        "; cellType=" & TypeName(report.Range("H47").Value2) & _
        "; cell=" & CStr(report.Range("H47").Value2)
    Exit Sub
Boom:
    Note "F int64", ErrorText(), "VT_I8 cell assignment raised"
End Sub

Private Sub ProbeSpecialCell(ByVal kind As Long, ByVal probe As String, ByVal addr As String)
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    Dim dest As Range
    status = probeSpecial(kind, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    Set dest = report.Range(addr)
    dest.Value2 = slot
    Note probe, "ok", "cellText=" & CellText(dest) & "; value2Type=" & TypeName(dest.Value2)
    Exit Sub
Boom:
    Note probe, ErrorText(), "special value assignment raised"
End Sub

Private Sub ProbeZeroRow()
    Dim slot As Variant
    Dim status As Long
    Dim dest As Range
    On Error GoTo MakeBoom
    status = probeSpecial(4, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    On Error GoTo ResizeBoom
    Set dest = report.Range("H51").Resize(0, 2)
    Note "F zero-row-resize", "ok", "Resize(0,2).Address=" & dest.Address & _
        "; rows=" & CStr(dest.Rows.Count) & "; cols=" & CStr(dest.Columns.Count)
TryAssign:
    On Error GoTo AssignBoom
    If dest Is Nothing Then Set dest = report.Range("H51")
    dest.Value2 = slot
    Note "F zero-row-assign", "ok", "assignment of 0-by-2 VT_R8 array to " & _
        dest.Address & " was accepted"
    Exit Sub
MakeBoom:
    NotRun "F zero-row", "probeSpecial(4) failed: " & ErrorText()
    Exit Sub
ResizeBoom:
    Note "F zero-row-resize", ErrorText(), "Range.Resize(0, 2) raised"
    Resume TryAssign
AssignBoom:
    Note "F zero-row-assign", ErrorText(), "assigning the 0-by-2 array raised"
End Sub

Private Sub GroupG()
    On Error GoTo Boom
    Dim slot As Variant
    Dim status As Long
    status = probeFail(slot)
    If status = ProbeStatusFail Then Err.Raise 20003, "NimProbe", CStr(slot)
    Note "G raise-20003", "no-raise", "status=" & CStr(status) & "; result=" & CStr(slot)
    Exit Sub
Boom:
    Note "G raise-20003", ErrorText(), _
        "Err.Number=" & CStr(Err.Number) & "; Err.Source=" & Err.Source & _
        "; Err.Description=" & Err.Description
End Sub

Public Function ProbeRangeUdf(ByRef cells As Variant) As Variant
    Dim obj As String
    Dim kind As String
    Dim readable As String
    Dim v As Variant
    Dim slot As Variant
    Dim status As Long
    obj = IIf(IsObject(cells), "yes", "no")
    kind = TypeName(cells)
    On Error Resume Next
    If IsObject(cells) Then v = cells.Value2 Else v = cells
    If Err.Number <> 0 Then
        readable = "no " & CStr(Err.Number) & " " & Err.Description
        Err.Clear
    Else
        readable = "yes type=" & TypeName(v)
    End If
    On Error GoTo 0
    status = probeVariant(v, slot)
    ProbeRangeUdf = "TypeName=" & kind & "; IsObject=" & obj & "; Value2=" & readable & _
        "; dllStatus=" & CStr(status) & "; dll=" & CStr(slot)
End Function

Public Function ProbeRaiseUdf(ByVal x As Double) As Variant
    Err.Raise 20003, "NimProbe", "raised in udf"
End Function

Public Function ProbeArrayUdf(ByVal r As Range) As Variant
    Dim slot As Variant
    Dim status As Long
    status = probeDoubleGrid(r.Rows.Count, r.Columns.Count, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    ProbeArrayUdf = slot
End Function

Public Function ProbeScaleUdf(ByVal x As Double) As Variant
    Dim status As Long
    status = probeScale(x, ProbeScaleUdf)
    If status <> 0 Then Err.Raise 20001, "NimProbe", "probeScale status " & CStr(status)
End Function

Public Function ProbeInt64Udf() As Variant
    Dim slot As Variant
    Dim status As Long
    status = probeInt64(slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    ProbeInt64Udf = slot
End Function

Public Function ProbeNanUdf() As Variant
    Dim slot As Variant
    Dim status As Long
    status = probeSpecial(1, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    ProbeNanUdf = slot
End Function

Private Sub GroupH()
    On Error GoTo Boom
    Dim wrote As String
    report.Range("L2").Formula = "=ProbeRangeUdf(H20)"
    report.Range("L3").Formula = "=ProbeRaiseUdf(1)"
    wrote = WriteArrayFormula(report.Range("L4"), "=ProbeArrayUdf(H40:J41)")
    report.Range("L7").Formula = "=ProbeInt64Udf()"
    report.Range("L8").Formula = "=ProbeNanUdf()"
    Note "H udf-range", "ok", "L2=" & CellText(report.Range("L2"))
    Note "H udf-raise", "ok", "L3.Text=" & CellText(report.Range("L3"))
    Note "H udf-array", "ok", "L4=" & CellText(report.Range("L4")) & _
        "; M4=" & CellText(report.Range("M4")) & "; L5=" & CellText(report.Range("L5")) & _
        "; spill=" & SpillText(report.Range("L4")) & "; written with " & wrote
    Note "H udf-int64", "ok", Shown(report.Range("L7"))
    Note "H udf-nan", "ok", Shown(report.Range("L8"))
    ' A formula left in the saved workbook could call the DLL after the unload.
    report.Range("L2:N8").ClearContents
    ProbeManyFormulas
    Exit Sub
Boom:
    NotRun "H ", "group H raised: " & ErrorText()
End Sub

' Formula2 does not exist before dynamic arrays, so it is named late.
Private Function WriteArrayFormula(ByVal cell As Range, ByVal text As String) As String
    Dim reason As String
    On Error GoTo NoFormula2
    CallByName cell, "Formula2", VbLet, text
    WriteArrayFormula = "Formula2; Formula2 reads " & CStr(CallByName(cell, "Formula2", VbGet)) & _
        "; Formula reads " & cell.Formula
    Exit Function
NoFormula2:
    reason = ErrorText()
    Resume UseFormula
UseFormula:
    On Error GoTo 0
    cell.Formula = text
    WriteArrayFormula = "Formula, because Formula2 raised " & reason & _
        "; Formula reads " & cell.Formula
End Function

Private Function Shown(ByVal r As Range) As String
    On Error GoTo Boom
    Shown = "text=" & r.Text & "; value2Type=" & TypeName(r.Value2) & _
        "; value2=" & CStr(r.Value2)
    Exit Function
Boom:
    Shown = ErrorText()
End Function

Private Sub ProbeManyFormulas()
    Dim mode As Long
    Dim changed As Boolean
    Dim i As Long
    Dim start As Double
    Dim written As Double
    Dim elapsed As Double
    On Error GoTo Boom
    mode = Application.Calculation
    Application.Calculation = xlCalculationManual
    changed = True
    report.Range("T1:T10000").ClearContents
    start = Timer
    For i = 1 To 10000
        report.Cells(i, 20).Formula = "=ProbeScaleUdf(" & CStr(i) & ")"
    Next i
    written = SecondsSince(start)
    start = Timer
    report.Range("T1:T10000").Calculate
    elapsed = SecondsSince(start)
    Note "H udf-10000", "ok", "calculateSeconds=" & Format$(elapsed, "0.000") & _
        "; writeSeconds=" & Format$(written, "0.000") & _
        "; T10000=" & CStr(report.Range("T10000").Value2) & _
        "; manual mode, Range.Calculate of 10000 ProbeScaleUdf formulas"
Restore:
    On Error Resume Next
    report.Range("T1:T10000").ClearContents
    If changed Then Application.Calculation = mode
    Exit Sub
Boom:
    Note "H udf-10000", ErrorText(), "timing 10000 formulas raised"
    Resume Restore
End Sub

Private Function SpillText(ByVal r As Range) As String
    On Error GoTo Boom
    Dim spilled As Variant
    spilled = CallByName(r, "HasSpill", VbGet)
    SpillText = "HasSpill=" & CStr(spilled)
    Exit Function
Boom:
    SpillText = "HasSpill unavailable " & CStr(Err.Number) & " " & Err.Description
End Function

Private Function SaveWorkbook() As Boolean
    On Error GoTo Boom
    ThisWorkbook.Save
    SaveWorkbook = True
    Exit Function
Boom:
    SaveWorkbook = False
End Function

Private Sub GroupI()
    On Error GoTo Boom
    If Not RunLargeTiming Then
        NotRun "I ", "RunLargeTiming is False"
        Exit Sub
    End If
    If Not SaveWorkbook() Then
        NotRun "I ", "ThisWorkbook.Save failed, so the large timing was not tried"
        Exit Sub
    End If
    TimeByRef
    TimeLocal
    TimeRange
    Exit Sub
Boom:
    NotRun "I ", "group I raised: " & ErrorText()
End Sub

Private Sub TimeByRef()
    On Error GoTo Boom
    Dim data() As Double
    Dim start As Double
    Dim value As Variant
    ReDim data(1 To 200000, 1 To 96)
    data(1, 1) = 1.25
    data(200000, 96) = 2.5
    start = Timer
    value = EchoOwn(data)
    Note "I byref-result", "ok", "seconds=" & Format$(SecondsSince(start), "0.000") & _
        "; corner=" & CStr(value(200000, 96))
    Exit Sub
Boom:
    Note "I byref-result", ErrorText(), "ByRef result timing raised"
End Sub

Private Sub TimeLocal()
    On Error GoTo Boom
    Dim data() As Double
    Dim start As Double
    Dim value As Variant
    ReDim data(1 To 200000, 1 To 96)
    data(1, 1) = 1.25
    data(200000, 96) = 2.5
    start = Timer
    value = EchoLocal(data)
    Note "I local-assign", "ok", "seconds=" & Format$(SecondsSince(start), "0.000") & _
        "; corner=" & CStr(value(200000, 96))
    Exit Sub
Boom:
    Note "I local-assign", ErrorText(), "local-then-assign timing raised"
End Sub

Private Sub TimeRange()
    On Error GoTo Boom
    Dim data() As Double
    Dim slot As Variant
    Dim status As Long
    Dim start As Double
    Dim sheet As Worksheet
    Dim alerts As Boolean
    ReDim data(1 To 200000, 1 To 96)
    data(1, 1) = 1.25
    status = probeEchoDoubles(data, slot)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(slot)
    Set sheet = ThisWorkbook.Worksheets.Add
    start = Timer
    sheet.Range("A1").Resize(200000, 96).Value2 = slot
    Note "I range-value2", "ok", "seconds=" & Format$(SecondsSince(start), "0.000") & _
        "; A1=" & CStr(sheet.Range("A1").Value2)
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    sheet.Delete
    Application.DisplayAlerts = alerts
    Exit Sub
Boom:
    Note "I range-value2", ErrorText(), "Range.Value2 assignment of 200000 x 96 raised"
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not sheet Is Nothing Then sheet.Delete
    Application.DisplayAlerts = True
End Sub

Private Function EchoOwn(ByRef data As Variant) As Variant
    Dim status As Long
    status = probeEchoDoubles(data, EchoOwn)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(EchoOwn)
End Function

Private Function EchoLocal(ByRef data As Variant) As Variant
    Dim status As Long
    Dim local As Variant
    status = probeEchoDoubles(data, local)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(local)
    EchoLocal = local
End Function

Private Sub GroupJ()
    On Error GoTo Boom
    Dim saved As Boolean
    Note "J about-to-unload", "about to unload", _
        "table so far is written; saving, then FreeLibrary until GetModuleHandleW is 0"
    saved = SaveWorkbook()
    If Not saved Then
        NotRun "J ", "ThisWorkbook.Save failed, so the unload was not tried"
        Exit Sub
    End If
    UnloadAndCall
    SwapAndCall
    Exit Sub
Boom:
    NotRun "J ", "group J raised before the unload: " & ErrorText()
End Sub

Private Sub UnloadAndCall()
    On Error GoTo Boom
    Dim handle As LongPtr
    Dim freed As Long
    Dim slot As Variant
    Dim status As Long
    Dim dllName As String
    dllName = ProbeDll
    freed = FreeProbe()
    handle = GetModuleHandleW(StrPtr(dllName))
    status = probePing(slot)
    Note "J after-unload", "ok", "freed=" & CStr(freed) & "; handleAfter=" & CStr(handle) & _
        "; status=" & CStr(status) & "; result=" & CStr(slot)
SaveAfter:
    On Error Resume Next
    ThisWorkbook.Save
    Exit Sub
Boom:
    Note "J after-unload", ErrorText(), "call after FreeLibrary raised"
    Resume SaveAfter
End Sub

Private Function FreeProbe() As Long
    Dim handle As LongPtr
    Dim i As Long
    Dim dllName As String
    Dim freed As Long
    dllName = ProbeDll
    For i = 1 To 32
        handle = GetModuleHandleW(StrPtr(dllName))
        If handle = 0 Then Exit For
        If FreeLibrary(handle) = 0 Then Exit For
        freed = freed + 1
    Next i
    FreeProbe = freed
End Function

' Copy NimProbeNext.dll over the loaded DLL's file, then ask which text answers.
Private Sub SwapAndCall()
    Dim source As String
    Dim backup As String
    Dim kept As String
    Dim slot As Variant
    Dim status As Long
    Dim handle As LongPtr
    Dim freed As Long
    On Error GoTo BackupBoom
    source = FolderOf(dllPath) & NextDll
    backup = FolderOf(dllPath) & BackupDll
    freed = FreeProbe()
    If FileExists(backup) Then
        kept = "a backup was already there and is kept: " & backup
    Else
        FileCopy dllPath, backup
        kept = "copied to " & backup
    End If
    Note "J backup", "ok", kept
    On Error GoTo SwapBoom
    FileCopy source, dllPath
    Note "J swap", "ok", "copied " & NextDll & " over " & dllPath & "; freed before=" & CStr(freed)
CallAgain:
    On Error GoTo CallBoom
    SaveWorkbook
    handle = LoadLibraryW(StrPtr(dllPath))
    status = probePing(slot)
    Note "J call-after-swap", "ok", "result=" & CStr(slot) & _
        " (pong-next is the swapped file, pong the old one); status=" & CStr(status) & _
        "; LoadLibraryW=" & CStr(handle)
    SaveWorkbook
    Exit Sub
BackupBoom:
    Note "J backup", ErrorText(), "no copy of NimProbe.dll could be kept"
    NotRun "J ", "no backup of NimProbe.dll, so it was not overwritten"
    Exit Sub
SwapBoom:
    Note "J swap", ErrorText(), "copy over " & dllPath & " refused or failed (70 is a file " & _
        "still held); freed before=" & CStr(freed)
    Resume CallAgain
CallBoom:
    Note "J call-after-swap", ErrorText(), "call after the swap raised"
End Sub

