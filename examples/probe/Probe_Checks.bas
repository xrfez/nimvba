Attribute VB_Name = "ProbeChecks"
Option Explicit

' Set False to skip the 200000 x 96 timing rows.
Public Const RunLargeTiming As Boolean = True

Private Const ResultName As String = "ProbeResults"
Private Const ProbeDll As String = "NimProbe.dll"
Private Const NextDll As String = "NimProbeNext.dll"
Private Const BackupDll As String = "NimProbe.original.dll"

Private report As Worksheet
Private rowCount As Long
Private writeFailure As String
Private dllPath As String

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function probePing Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probePingFresh Lib "NimProbe.dll" Alias "probePing" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeText Lib "NimProbe.dll" (ByVal text As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeTextOut Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeVariant Lib "NimProbe.dll" (ByRef value As Variant, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeScale Lib "NimProbe.dll" (ByVal x As Double, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeDoubleGrid Lib "NimProbe.dll" (ByVal rows As Long, ByVal cols As Long, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeInt64 Lib "NimProbe.dll" (ByRef result As Variant) As Long
Private Declare PtrSafe Function probeSpecial Lib "NimProbe.dll" (ByVal kind As Long, ByRef result As Variant) As Long
Private Declare PtrSafe Function probeEchoDoubles Lib "NimProbe.dll" (ByRef values As Variant, ByRef result As Variant) As Long

Public Sub RunProbes()
    Dim updating As Boolean
    Dim reason As String
    updating = Application.ScreenUpdating
    writeFailure = ""
    On Error GoTo Boom
    Set report = Nothing
    Set report = ResultSheet()
    If Len(ThisWorkbook.Path) = 0 Then
        StopUnsaved
        Exit Sub
    End If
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

' An unsaved workbook has no folder, so every DLL row would be error 53. One row, no save.
Private Sub StopUnsaved()
    report.Range("A1:C400").ClearContents
    report.Range("A1").NumberFormat = "@"
    report.Range("B1").NumberFormat = "@"
    report.Range("C1").NumberFormat = "@"
    report.Range("A1").Value = "stopped"
    report.Range("B1").Value = "not saved"
    report.Range("C1").Value = "ThisWorkbook.Path is empty; save this workbook as a macro-enabled file beside the DLLs, then run again"
    ShowReport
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
    names = names & "A onedrive|A onedrive-commercial|A onedrive-consumer|"
    names = names & "B load-absolute|B bare-declare|"
    names = names & "C result-byref|C local-variant|"
    names = names & "D text-hello|D text-jorg|D text-surrogate|D text-nul|D text-empty|"
    names = names & "D text-null|D text-out|"
    names = names & "E value2-rect|E double-2d|"
    names = names & "F double-grid|F int64|F nan|F inf|F neginf|"
    names = names & "F zero-row-resize|F zero-row-assign|"
    names = names & "H udf-range|H udf-raise|H udf-array|H udf-int64|H udf-nan|"
    names = names & "I byref-result|I local-assign|"
    names = names & "J about-to-unload|J backup|J unload|J swap|J reload|J call-fresh|J call-cached|"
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

Private Function EnvText(ByVal variable As String) As String
    Dim value As String
    value = Environ(variable)
    If Len(value) = 0 Then
        EnvText = "(empty)"
    Else
        EnvText = value
    End If
End Function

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
    Note "A onedrive", EnvText("OneDrive"), "Environ OneDrive, printed only"
    Note "A onedrive-commercial", EnvText("OneDriveCommercial"), _
        "Environ OneDriveCommercial, printed only"
    Note "A onedrive-consumer", EnvText("OneDriveConsumer"), _
        "Environ OneDriveConsumer, printed only"
    Exit Sub
Boom:
    NotRun "A ", "group A raised: " & ErrorText()
End Sub

Private Sub GroupB()
    ProbeLoad
    ProbeBare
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

Private Function ScaleOwnResult(ByVal x As Double) As Variant
    Dim status As Long
    status = probeScale(x, ScaleOwnResult)
    If status <> 0 Then Err.Raise 20001, "NimProbe", "probeScale status " & CStr(status)
End Function

Private Function ScaleLocal(ByVal x As Double) As Variant
    Dim status As Long
    Dim localResult As Variant
    status = probeScale(x, localResult)
    If status <> 0 Then Err.Raise 20001, "NimProbe", "probeScale status " & CStr(status)
    ScaleLocal = localResult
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
    Exit Sub
Boom:
    NotRun "E ", "scratch setup raised: " & ErrorText()
End Sub

Private Sub GroupE()
    Dim b() As Double
    Dim v As Variant
    On Error GoTo Boom
    ReDim b(1 To 2, 1 To 3)
    b(1, 1) = 9
    v = report.Range("H20:J22").Value2
    ProbeVarRow "E value2-rect", v
    ProbeVarRow "E double-2d", b
    Exit Sub
Boom:
    NotRun "E ", "group E raised: " & ErrorText()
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
        dest.Address & " was accepted; cell=" & CellText(report.Range("H51"))
    Exit Sub
MakeBoom:
    NotRun "F zero-row", "probeSpecial(4) failed: " & ErrorText()
    Exit Sub
ResizeBoom:
    Note "F zero-row-resize", ErrorText(), "Range.Resize(0, 2) raised"
    Resume TryAssign
AssignBoom:
    Note "F zero-row-assign", ErrorText(), "assigning the 0-by-2 array raised; cell=" & _
        CellText(report.Range("H51"))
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

Private Function CalculationText() As String
    Dim mode As Long
    mode = Application.Calculation
    If mode = xlCalculationAutomatic Then
        CalculationText = "automatic " & CStr(mode)
    ElseIf mode = xlCalculationManual Then
        CalculationText = "manual " & CStr(mode)
    Else
        CalculationText = "other " & CStr(mode)
    End If
End Function

Private Sub GroupH()
    On Error GoTo Boom
    Dim wrote As String
    Dim modeText As String
    Dim calcErr As String
    modeText = CalculationText()
    report.Range("L2").Formula = "=ProbeRangeUdf(H20)"
    report.Range("L3").Formula = "=ProbeRaiseUdf(1)"
    wrote = WriteArrayFormula(report.Range("L4"), "=ProbeArrayUdf(H40:J41)")
    report.Range("L7").Formula = "=ProbeInt64Udf()"
    report.Range("L8").Formula = "=ProbeNanUdf()"
    On Error Resume Next
    report.Range("L2:N8").Calculate
    If Err.Number <> 0 Then
        calcErr = " ERROR " & CStr(Err.Number) & " " & Err.Description
        Err.Clear
    End If
    On Error GoTo Boom
    modeText = modeText & calcErr
    Note "H udf-range", "ok", "calculation=" & modeText & "; L2=" & CellText(report.Range("L2"))
    Note "H udf-raise", "ok", "calculation=" & modeText & "; L3.Text=" & CellText(report.Range("L3"))
    Note "H udf-array", "ok", "calculation=" & modeText & "; L4=" & CellText(report.Range("L4")) & _
        "; M4=" & CellText(report.Range("M4")) & "; L5=" & CellText(report.Range("L5")) & _
        "; spill=" & SpillText(report.Range("L4")) & "; written with " & wrote
    Note "H udf-int64", "ok", "calculation=" & modeText & "; " & Shown(report.Range("L7"))
    Note "H udf-nan", "ok", "calculation=" & modeText & "; " & Shown(report.Range("L8"))
    ' A formula left in the saved workbook could call the DLL after the unload.
    report.Range("L2:N8").ClearContents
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

Private Function EchoOwn(ByRef data As Variant) As Variant
    Dim status As Long
    status = probeEchoDoubles(data, EchoOwn)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(EchoOwn)
End Function

Private Function EchoLocal(ByRef data As Variant) As Variant
    Dim status As Long
    Dim localResult As Variant
    status = probeEchoDoubles(data, localResult)
    If status <> 0 Then Err.Raise 20001, "NimProbe", CStr(localResult)
    EchoLocal = localResult
End Function

' The folder of a file, with its last separator.
Private Function FolderOf(ByVal path As String) As String
    FolderOf = Left$(path, InStrRev(path, "\"))
End Function

Private Sub GroupJ()
    On Error GoTo BeforeBoom
    Dim baseBefore As LongPtr
    Note "J about-to-unload", "about to unload", _
        "table so far is written; saving, then unload, then swap, then reload"
    If Not SaveWorkbook() Then
        NotRun "J ", "ThisWorkbook.Save failed, so the unload was not tried"
        Exit Sub
    End If
    If Not KeepBackup() Then Exit Sub
    If Not UnloadProbe(baseBefore) Then Exit Sub
    If Not SwapProbe() Then Exit Sub
    ReloadAndCall baseBefore
    Exit Sub
BeforeBoom:
    NotRun "J ", "group J raised before the unload: " & ErrorText()
End Sub

' Copy the loaded file aside. On failure nothing after this runs.
Private Function KeepBackup() As Boolean
    Dim backup As String
    On Error GoTo Boom
    backup = FolderOf(dllPath) & BackupDll
    FileCopy dllPath, backup
    Note "J backup", "ok", "copied " & dllPath & " to " & backup & " while the DLL was still loaded"
    KeepBackup = True
    Exit Function
Boom:
    Note "J backup", ErrorText(), "no copy of NimProbe.dll could be kept while it was loaded"
    NotRun "J ", "no backup of NimProbe.dll, so it was not unloaded or overwritten"
    KeepBackup = False
End Function

' Record the base, then FreeLibrary until the module is gone. No call.
Private Function UnloadProbe(ByRef baseBefore As LongPtr) As Boolean
    Dim after As LongPtr
    Dim freed As Long
    Dim handle As LongPtr
    Dim i As Long
    Dim dllName As String
    On Error GoTo Boom
    dllName = ProbeDll
    baseBefore = GetModuleHandleW(StrPtr(dllName))
    For i = 1 To 32
        handle = GetModuleHandleW(StrPtr(dllName))
        If handle = 0 Then Exit For
        If FreeLibrary(handle) = 0 Then Exit For
        freed = freed + 1
    Next i
    after = GetModuleHandleW(StrPtr(dllName))
    Note "J unload", "ok", "base=" & CStr(baseBefore) & "; freed=" & CStr(freed) & _
        "; handleAfter=" & CStr(after)
    UnloadProbe = True
    Exit Function
Boom:
    Note "J unload", ErrorText(), "FreeLibrary raised; the file was not overwritten"
    NotRun "J ", "unload failed, so the DLL file was not overwritten"
    UnloadProbe = False
End Function

Private Function SwapProbe() As Boolean
    Dim source As String
    Dim held As String
    On Error GoTo Boom
    source = FolderOf(dllPath) & NextDll
    FileCopy source, dllPath
    Note "J swap", "ok", "copied " & NextDll & " over " & dllPath
    SwapProbe = True
    Exit Function
Boom:
    held = ""
    If Err.Number = 70 Then held = " (70 means the file is still held)"
    Note "J swap", ErrorText(), "copy over " & dllPath & " refused or failed" & held
    NotRun "J ", "the swap failed, so nothing was reloaded or called"
    SwapProbe = False
End Function

' True only when a call returned 0 and its result is the text pong-next. A result that is not
' text (Empty after a stale jump, an array) is False, never a type mismatch.
Private Function ReturnedPongNext(ByVal status As Long, ByVal slot As Variant) As Boolean
    If status <> 0 Then Exit Function
    If TypeName(slot) <> "String" Then Exit Function
    ReturnedPongNext = (CStr(slot) = "pong-next")
End Function

' What a call that did not return pong-next gave: its status, its type and any text.
Private Function PingDetail(ByVal status As Long, ByVal slot As Variant) As String
    PingDetail = "status=" & CStr(status) & "; TypeName=" & TypeName(slot)
    If TypeName(slot) = "String" Then PingDetail = PingDetail & "; text=" & CStr(slot)
End Function

' Load by absolute path, save the two about-to-call rows, then call.
Private Sub ReloadAndCall(ByVal baseBefore As LongPtr)
    Dim handle As LongPtr
    Dim after As LongPtr
    Dim changed As String
    Dim dllName As String
    Dim slot As Variant
    Dim status As Long
    Dim detail As String
    On Error GoTo ReloadBoom
    dllName = ProbeDll
    handle = LoadLibraryW(StrPtr(dllPath))
    after = GetModuleHandleW(StrPtr(dllName))
    If after <> baseBefore Then changed = "yes" Else changed = "no"
    Note "J reload", "ok", "LoadLibraryW=" & CStr(handle) & "; baseBefore=" & CStr(baseBefore) & _
        "; baseAfter=" & CStr(after) & "; changed=" & changed
    If handle = 0 Then
        NotRun "J call-", "LoadLibraryW returned 0, so neither ping was called"
        Exit Sub
    End If
    Note "J call-fresh", "about to call", _
        "about to call; if this is still here, the call ended Excel"
    Note "J call-cached", "about to call", _
        "about to call; if this is still here, the call ended Excel"
    If Not SaveWorkbook() Then
        NotRun "J call-", "save before the calls failed, so neither ping was called"
        Exit Sub
    End If
    On Error GoTo FreshBoom
    slot = Empty
    status = probePingFresh(slot)
    If ReturnedPongNext(status, slot) Then
        detail = "result=" & CStr(slot) & "; status=" & CStr(status) & _
            " (pong-next is the swapped file, pong the old one)"
        Note "J call-fresh", "ok", detail
    Else
        Note "J call-fresh", "stale or wrong", PingDetail(status, slot)
    End If
    SaveWorkbook
    On Error GoTo CachedBoom
    slot = Empty
    status = probePing(slot)
    If ReturnedPongNext(status, slot) Then
        detail = "result=" & CStr(slot) & "; status=" & CStr(status) & _
            " (pong-next is the swapped file, pong the old one)"
        Note "J call-cached", "ok", detail
    Else
        Note "J call-cached", "stale or wrong", PingDetail(status, slot)
    End If
    SaveWorkbook
    Exit Sub
ReloadBoom:
    Note "J reload", ErrorText(), "LoadLibraryW by absolute path raised"
    NotRun "J call-", "reload raised, so neither ping was called"
    Exit Sub
FreshBoom:
    Note "J call-fresh", ErrorText(), "probePingFresh raised"
    SaveWorkbook
    Resume CallCached
CallCached:
    On Error GoTo CachedBoom
    slot = Empty
    status = probePing(slot)
    If ReturnedPongNext(status, slot) Then
        detail = "result=" & CStr(slot) & "; status=" & CStr(status) & _
            " (pong-next is the swapped file, pong the old one)"
        Note "J call-cached", "ok", detail
    Else
        Note "J call-cached", "stale or wrong", PingDetail(status, slot)
    End If
    SaveWorkbook
    Exit Sub
CachedBoom:
    Note "J call-cached", ErrorText(), "probePing raised"
    SaveWorkbook
End Sub
