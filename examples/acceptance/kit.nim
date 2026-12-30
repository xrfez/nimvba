## The acceptance runner, rendered from the row table as `Acceptance.bas`.
##
## The procedures are fixed. Everything else — one `Select Case` arm per row, the
## row ids, the row count and the index of the first risky row — comes from the table.
import std/strutils
import rows

const declarations = [
  "' z-freed frees Accept.dll behind its module's back.",
  "Private Declare PtrSafe Function GetModuleHandleW Lib \"kernel32\" (ByVal name As LongPtr) " &
    "As LongPtr",
  "Private Declare PtrSafe Function FreeLibrary Lib \"kernel32\" (ByVal dll As LongPtr) As Long",
  "Private got As Variant",
  "' Late bound: a property an older Excel lacks fails one row, not the whole compile.",
  "Private work As Object",
  "Private v As Variant",
  "Private res As Variant",
  "Private dd() As Double",
  "Private ll() As Long",
  "Private bigBook As Workbook",
  "Private bigSheet As Worksheet",
  "Private bigData As Variant",
  "Private mark As Double",
  "Private k As Long",
  "Private unknownCount As Long",
  "Private unknownNames As String",
  "Private xlmRefused As Long",
  "Private xlmFree As Long",
  "Private xlmNames As String",
  "Private xlmStep As String",
  "Private xlmAccepted As Long",
  "Private xlmShown As String",
  "Private xlmCode As Long",
  "Private dllName As String",
  "Private handle As LongPtr",
  "Private frees As Long",
]

const showing = [
  "",
  "' What value holds as one line: a value, a list or a table, cut at 200 characters.",
  "Private Function Shown(value As Variant) As String",
  "    Dim s As String, r As Long, c As Long",
  "    On Error GoTo Unshown",
  "    If Not IsArray(value) Then",
  "        s = Piece(value)",
  "    ElseIf IsTable(value) Then",
  "        For r = LBound(value, 1) To UBound(value, 1)",
  "            If r > LBound(value, 1) Then",
  "                s = s & \"; \"",
  "            End If",
  "            For c = LBound(value, 2) To UBound(value, 2)",
  "                If c > LBound(value, 2) Then",
  "                    s = s & \", \"",
  "                End If",
  "                s = s & Piece(value(r, c))",
  "                If Len(s) > 200 Then",
  "                    Exit For",
  "                End If",
  "            Next",
  "            If Len(s) > 200 Then",
  "                Exit For",
  "            End If",
  "        Next",
  "    Else",
  "        For r = LBound(value) To UBound(value)",
  "            If r > LBound(value) Then",
  "                s = s & \", \"",
  "            End If",
  "            s = s & Piece(value(r))",
  "            If Len(s) > 200 Then",
  "                Exit For",
  "            End If",
  "        Next",
  "    End If",
  "    If Len(s) > 200 Then",
  "        s = Left$(s, 197) & \"...\"",
  "    End If",
  "    Shown = s",
  "    Exit Function",
  "Unshown:",
  "    Shown = Left$(s, 150) & \" (cannot show the rest: error \" & Err.Number & \")\"",
  "End Function",
  "",
  "' One element: text in quotes, Empty, Null, an error, the type of an object or array, " &
    "or as CStr.",
  "Private Function Piece(x As Variant) As String",
  "    If IsObject(x) Or IsArray(x) Then",
  "        Piece = \"<\" & TypeName(x) & \">\"",
  "    ElseIf IsNull(x) Then",
  "        Piece = \"Null\"",
  "    ElseIf IsEmpty(x) Then",
  "        Piece = \"Empty\"",
  "    ElseIf VarType(x) = vbString Then",
  "        Piece = \"\"\"\" & Replace(Replace(x, vbCr, \" \"), vbLf, \" \") & \"\"\"\"",
  "    ElseIf IsError(x) Then",
  "        Piece = ErrorText(x)",
  "    Else",
  "        Piece = CStr(x)",
  "    End If",
  "End Function",
  "",
  "' An Excel error value as \"<Error N>\", or \"<Error>\" when the number will not convert.",
  "Private Function ErrorText(x As Variant) As String",
  "    On Error Resume Next",
  "    ErrorText = \"<Error \" & CLng(x) & \">\"",
  "    If Err.Number <> 0 Then",
  "        ErrorText = \"<Error>\"",
  "    End If",
  "End Function",
  "",
  "' Whether value is an array of two dimensions or more.",
  "Private Function IsTable(value As Variant) As Boolean",
  "    Dim upper As Long",
  "    On Error Resume Next",
  "    upper = UBound(value, 2)",
  "    IsTable = Err.Number = 0",
  "End Function",
]
  ## What `got` held, for a row whose `check` raised: `Judge` adds it to the error.
  ## An Excel error value is `<Error N>`, or `<Error>` when `CLng` raises.

func pad(line: string, n: int): string =
  if line.len == 0:
    ""
  else:
    " ".repeat(n) & line

func crlf(lines: seq[string]): string =
  var s = ""
  for line in lines:
    if s.len > 0:
      s.add "\r\n"
    s.add line
  s.add "\r\n"
  s

const scaleProbe = [
  "Private Function MeasureScale() As String",
  "    Const rows As Long = 20000, columns As Long = 96, cellRows As Long = 2000",
  "    Dim scratch As Workbook, target As Range, seed As Variant, data As Variant",
  "    Dim vbaScaled() As Double, dllScaled As Variant",
  "    Dim vbaMedians() As Double, dllMedians As Variant",
  "    Dim sorted(1 To columns) As Double, report As String",
  "    Dim r As Long, c As Long, k As Long, passes As Long",
  "    Dim value As Double, started As Double, elapsed As Double",
  "    Dim updating As Boolean, calculation As XlCalculation",
  "    updating = Application.ScreenUpdating",
  "    calculation = Application.Calculation", "    On Error GoTo Failed",
  "    Application.ScreenUpdating = False",
  "    Application.Calculation = xlCalculationManual",
  "    Set scratch = Workbooks.Add(xlWBATWorksheet)",
  "    Set target = scratch.Worksheets(1).Range(\"A1\").Resize(rows, columns)",
  "    value = Rnd(-1)", "    Randomize 1", "    ReDim seed(1 To rows, 1 To columns)",
  "    For r = 1 To rows", "        For c = 1 To columns",
  "            seed(r, c) = CDbl(Int(Rnd * 1000000#))", "        Next c", "    Next r",
  "    target.Value2 = seed", "", "    passes = 0", "    started = Timer", "    Do",
  "        data = target.Value2", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = \"seconds: \" & ScalePart(\"read 20000 x 96\", elapsed, passes)", "",
  "    passes = 0", "    started = Timer", "    Do",
  "        ReDim vbaScaled(1 To rows, 1 To columns)", "        For r = 1 To rows",
  "            For c = 1 To columns", "                value = data(r, c)",
  "                vbaScaled(r, c) = value * 3#", "            Next c",
  "        Next r", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"times 3 VBA 20000 x 96\", elapsed, passes)",
  "", "    passes = 0", "    started = Timer", "    Do",
  "        dllScaled = MyLib.scaleBy(data, 3#)", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"times 3 DLL 20000 x 96\", elapsed, passes)",
  "", "    If UBound(dllScaled, 1) <> rows Or UBound(dllScaled, 2) <> columns Then",
  "        MeasureScale = \"FAIL: times 3: the DLL result has the wrong size\"",
  "        GoTo Cleanup", "    End If", "    For r = 1 To rows",
  "        For c = 1 To columns",
  "            If dllScaled(r, c) <> vbaScaled(r, c) Then",
  "                MeasureScale = \"FAIL: times 3 differs at row \" & r & \", column \" & c",
  "                GoTo Cleanup", "            End If", "        Next c", "    Next r",
  "", "    passes = 0", "    started = Timer", "    Do",
  "        target.Value2 = dllScaled", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"write 20000 x 96\", elapsed, passes)", "",
  "    passes = 0", "    started = Timer", "    Do",
  "        ReDim vbaMedians(1 To rows, 1 To 1)", "        For r = 1 To rows",
  "            For c = 1 To columns", "                value = data(r, c)",
  "                k = c - 1", "                Do While k >= 1",
  "                    If sorted(k) <= value Then", "                        Exit Do",
  "                    End If", "                    sorted(k + 1) = sorted(k)",
  "                    k = k - 1", "                Loop",
  "                sorted(k + 1) = value", "            Next c",
  "            vbaMedians(r, 1) = (sorted(columns \\ 2) + sorted(columns \\ 2 + 1)) / 2#",
  "        Next r", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"median VBA 20000 x 96\", elapsed, passes)",
  "", "    passes = 0", "    started = Timer", "    Do",
  "        dllMedians = Accept.rowMedians(data)", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"median DLL 20000 x 96\", elapsed, passes)",
  "", "    If UBound(dllMedians, 1) <> rows Or UBound(dllMedians, 2) <> 1 Then",
  "        MeasureScale = \"FAIL: median: the DLL result has the wrong size\"",
  "        GoTo Cleanup", "    End If", "    For r = 1 To rows",
  "        If dllMedians(r, 1) <> vbaMedians(r, 1) Then",
  "            MeasureScale = \"FAIL: median differs at row \" & r",
  "            GoTo Cleanup", "        End If", "    Next r", "", "    passes = 0",
  "    started = Timer", "    Do",
  "        target.Offset(0, columns).Resize(rows, 1).Value2 = dllMedians",
  "        passes = passes + 1", "        elapsed = ScaleElapsed(started)",
  "    Loop While elapsed < 0.5",
  "    report = report & \", \" & ScalePart(\"write 20000 x 1\", elapsed, passes)", "",
  "    target.Value2 = seed", "    passes = 0", "    started = Timer", "    Do",
  "        For r = 1 To cellRows", "            For c = 1 To columns",
  "                value = target.Cells(r, c).Value2",
  "                target.Cells(r, c).Value2 = value * 3#", "            Next c",
  "        Next r", "        passes = passes + 1",
  "        elapsed = ScaleElapsed(started)", "    Loop While elapsed < 0.5",
  "    MeasureScale = report & \", \" & ScalePart(\"cell by cell 2000 x 96\", elapsed, passes)",
  "Cleanup:", "    On Error Resume Next", "    If Not scratch Is Nothing Then",
  "        scratch.Close False", "    End If",
  "    Application.Calculation = calculation",
  "    Application.ScreenUpdating = updating", "    Exit Function", "Failed:",
  "    MeasureScale = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description",
  "    Resume Cleanup", "End Function", "",
  "' One measurement: the seconds of one pass, and how many passes were timed.",
  "Private Function ScalePart(label As String, elapsed As Double, passes As Long) As String",
  "    ScalePart = label & \"=\" & Trim$(Str$(elapsed / passes)) & \", passes=\" & passes",
  "End Function", "", "Private Function ScaleElapsed(started As Double) As Double",
  "    ScaleElapsed = Timer - started", "    If ScaleElapsed < 0 Then",
  "        ScaleElapsed = ScaleElapsed + 86400#", "    End If", "End Function", "",
]

func renderRunner*(rows: seq[Row]): string =
  ## `Acceptance.bas` for `rows`: the fixed runner and one arm per row, in order.
  var ids: seq[string]
  var first = 0
  var arms: seq[string]
  for i, row in rows:
    ids.add row.id
    if first == 0 and row.kind == rkRisky:
      first = i + 1
    arms.add pad("Case " & $(i + 1), 8)
    for line in row.vba:
      arms.add pad(line, 12)
  var lines = @["Attribute VB_Name = \"Acceptance\"", "Option Explicit"]
  lines.add declarations
  lines.add "Private Const RowIds As String = \"" & ids.join("|") & "\""
  lines.add "Private Const RowCount As Long = " & $rows.len
  lines.add "Private Const FirstRisky As Long = " & $first
  lines.add ""
  lines.add @[
    "Public Sub RunAcceptance()",
    "    If ThisWorkbook.Path = \"\" Then",
    "        MsgBox \"Save the workbook before running.\"",
    "        Exit Sub",
    "    End If",
    "    Dim table As Worksheet, i As Long, started As Double, ids As Variant, pair As Variant",
    "    Set table = ThisWorkbook.Worksheets(1)",
    "    If ThisWorkbook.Worksheets.Count < 2 Then",
    "        ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(1)",
    "    End If",
    "    Set work = ThisWorkbook.Worksheets(2)",
    "    work.Cells.Clear",
    "    Application.Calculation = xlCalculationAutomatic",
    "    table.Range(\"A1\").Value2 = \"Row\"",
    "    table.Range(\"B1\").Value2 = \"Result\"",
    "    table.Range(\"C1\").Value2 = \"Detail\"",
    "    ids = Split(RowIds, \"|\")",
    "    For i = 1 To RowCount",
    "        table.Cells(i + 1, 1).Value2 = ids(i - 1)",
    "        table.Cells(i + 1, 2).Value2 = \"NOT RUN\"",
    "        table.Cells(i + 1, 3).Value2 = \"not reached\"",
    "    Next",
    "    For i = 1 To RowCount",
    "        If i >= FirstRisky Then",
    "            table.Cells(i + 1, 2).Value2 = \"about to run\"",
    "            table.Cells(i + 1, 3).Value2 = \"if this is still here, this row ended " &
      "or hung Excel\"",
    "            ThisWorkbook.Save",
    "        End If",
    "        got = Empty",
    "        mark = 0",
    "        started = Timer",
    "        RunRow i, got",
    "        pair = Judge(CStr(ids(i - 1)), got, Timer - started, mark)",
    "        table.Cells(i + 1, 2).Resize(1, 2).Value2 = pair",
    "    Next",
    "    ThisWorkbook.Save",
    "End Sub",
    "",
    "Private Sub RunRow(i As Long, ByRef got As Variant)",
    "    On Error GoTo Failed",
    "    Select Case i",
  ]
  lines.add arms
  lines.add @[
    "    End Select", "    Exit Sub", "Failed:",
    "    got = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description",
    "End Sub", "",
    "Private Function Judge(id As String, got As Variant, rowSeconds As Double, _",
    "        markSeconds As Double) As Variant", "    Dim failure As String",
    "    On Error GoTo Failed",
    "    Judge = Accept.check(id, got, ThisWorkbook.Path, rowSeconds, markSeconds)",
    "    Exit Function", "Failed:",
    "    ' Err first: Shown handles errors of its own, which clears it.",
    "    failure = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description",
    "    Judge = Array(\"NO VERDICT\", failure & \"; got \" & Shown(got))",
    "End Function",
  ]
  lines.add scaleProbe
  lines.add showing
  crlf(lines)

when isMainModule:
  import std/os
  let path =
    if paramCount() >= 1:
      paramStr(1)
    else:
      "Acceptance.bas"
  writeFile(path, renderRunner(kitRows))
