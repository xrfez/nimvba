## Source checks for the Excel demo. Remove either loader refusal, remove a
## SheetUnavailable error route, or replace Resume with GoTo to reproduce failure.
## The Basic example guide gives the corresponding workbook checks in Excel.

import std/[assertions, os, strutils]

let source = readFile(currentSourcePath().parentDir.parentDir /
    "examples" / "basic" / "Basic_Movable.bas").replace("\r\n", "\n")

proc checkOrder(start: string; steps: openArray[string]; message: string) =
  var position = source.find(start)
  doAssert position >= 0, "Missing " & start
  position += start.len
  for step in steps:
    position = source.find(step, position)
    doAssert position >= 0, message & " (expected " & step & ")"
    position += step.len

block otherFolder:
  checkOrder("Public Sub RunExample()", [
    "    RefuseOtherCopies dllPath\n",
    "        dllModule = LoadLibraryExW(",
    "Private Sub RefuseOtherCopies(",
    "If modules(index) <> expected Then",
    "loadedPath = LoadedModulePath(modules(index))",
    "DllName, vbTextCompare) = 0 Then",
    "DllName & \" is already loaded from\" & vbCrLf & _",
    "loadedPath & vbCrLf & \"Quit Excel completely, then reopen this workbook.\""
  ], "A DLL in another folder must be reported before loading")

block lostHandle:
  checkOrder("Public Sub RunExample()", [
    "    If dllModule = 0 Then\n",
    "        If GetModuleHandleW(StrPtr(dllPath)) <> 0 Then\n",
    "DllName & \" is already loaded. \" & _",
    "\"Quit Excel completely, then reopen this workbook.\"",
    "        dllModule = LoadLibraryExW(",
    "        NimBridge.nimvbaInit"
  ], "A loaded DLL with a lost workbook handle must be refused before initialization")

block sheetSetup:
  checkOrder("Public Sub RunExample()", [
    "    On Error GoTo SheetUnavailable\n",
    "    Set exampleSheet = ThisWorkbook.Worksheets(\"Example\")\n",
    "    exampleSheet.Range(\"C13\").Value2 = \"Running...\"\n",
    "    On Error GoTo Failed\n"
  ], "Missing or protected setup cells must go to the worksheet dialog")

block sheetResults:
  checkOrder("    NimBridge.nimvbaDeinit\n", [
    "    On Error GoTo SheetUnavailable\n    exampleSheet.Range(\"C11\").Value2 = sum\n",
    "    exampleSheet.Range(\"C12\").Value2 = resolvedPath\n",
    "    exampleSheet.Range(\"C13\").Value2 = \"DLL call completed.\"\n"
  ], "Worksheet result writes must go to the worksheet dialog on error")

block sheetErrorReport:
  checkOrder("\nFailed:\n", [
    "    failureMessage = Err.Description\n    Resume ReportFailure\n",
    "\nReportFailure:\n    On Error GoTo SheetUnavailable\n",
    "    exampleSheet.Range(\"C13\").Value2 = failureMessage\n",
    "    Exit Sub\n",
    "\nSheetUnavailable:\n",
    "MsgBox \"Add a worksheet named Example to this workbook and make sure C11, C12 and C13 can be edited.\""
  ], "The C13 error report must leave the active handler and use the worksheet dialog on error")
