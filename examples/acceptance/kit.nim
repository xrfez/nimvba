## The acceptance runner, rendered from the row table as `Acceptance.bas`.
##
## The three procedures are fixed. Everything else — one `Select Case` arm per row, the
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
  "Private dllName As String",
  "Private handle As LongPtr",
  "Private frees As Long"]

func pad(line: string; n: int): string =
  if line.len == 0: "" else: " ".repeat(n) & line

func crlf(lines: seq[string]): string =
  var s = ""
  for line in lines:
    if s.len > 0: s.add "\r\n"
    s.add line
  s.add "\r\n"
  s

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
  var lines = @[
    "Attribute VB_Name = \"Acceptance\"",
    "Option Explicit"]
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
    "    Select Case i"]
  lines.add arms
  lines.add @[
    "    End Select",
    "    Exit Sub",
    "Failed:",
    "    got = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description",
    "End Sub",
    "",
    "Private Function Judge(id As String, got As Variant, rowSeconds As Double, _",
    "        markSeconds As Double) As Variant",
    "    On Error GoTo Failed",
    "    Judge = Accept.check(id, got, ThisWorkbook.Path, rowSeconds, markSeconds)",
    "    Exit Function",
    "Failed:",
    "    Judge = Array(\"NO VERDICT\", \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & _",
    "        Err.Description)",
    "End Function"]
  crlf(lines)

when isMainModule:
  import std/os
  let path = if paramCount() >= 1: paramStr(1) else: "Acceptance.bas"
  writeFile(path, renderRunner(kitRows))
