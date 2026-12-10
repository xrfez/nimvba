## Tripwire for accidental deletion in examples/basic/Basic_Movable.bas only.
## Full-line ' comments are ignored before matching, so commenting out a required
## line fails. This file does not prove the macro runs. Acceptance is a run in
## desktop Excel.
##
## Saw fail by breaking that .bas: commented out ThisWorkbook.Path, the absolute
## path check, folder & DllName, the WorkbookDllPath call, LoadLibraryExW of
## dllPath, both GetModuleHandle compares, the bind Err.Raise, the
## RefuseOtherCopies call, the module compare, and the other-folder quit
## message; made the other-folder Err.Raise a Debug.Print; put Exit Sub first in
## RefuseOtherCopies; commented out nimvbaInit;
## moved nimvbaInit below nimAdd; wrapped nimvbaInit in an If;
## put Static nimInitialized back in code.

import std/[assertions, os, strutils]

let raw = readFile(currentSourcePath().parentDir.parentDir / "examples" / "basic" /
    "Basic_Movable.bas").replace("\r\n", "\n")

proc stripInlineComment(line: string): string =
  var inString = false
  var i = 0
  while i < line.len:
    if inString:
      if line[i] == '"':
        if i + 1 < line.len and line[i + 1] == '"':
          i += 2
          continue
        inString = false
      inc i
    elif line[i] == '\'':
      var endPos = i
      while endPos > 0 and line[endPos - 1] in {' ', '\t'}:
        dec endPos
      return line[0 ..< endPos]
    else:
      if line[i] == '"':
        inString = true
      inc i
  line

proc withoutComments(source: string): string =
  var kept: seq[string] = @[]
  for line in source.splitLines:
    let trimmed = line.strip(leading = true, trailing = false)
    if trimmed.len > 0 and trimmed[0] == '\'':
      continue
    kept.add stripInlineComment(line)
  kept.join("\n")

proc sliceProc(source, signature, closer: string): string =
  let start = source.find(signature)
  doAssert start >= 0, "Missing " & signature
  let fromBody = start + signature.len
  let closerAt = source.find("\n" & closer, fromBody)
  doAssert closerAt >= 0, "Missing " & closer & " after " & signature
  source[fromBody ..< closerAt]

proc findLine(text, line: string, start: int): int =
  ## Offset of the first line at or after `start` whose text, without indentation, is `line`.
  var pos = start
  while pos < text.len:
    let stop = text.find('\n', pos)
    let lineEnd = if stop < 0: text.len else: stop
    if text[pos ..< lineEnd].strip == line:
      return pos
    if stop < 0:
      break
    pos = stop + 1
  -1

let code = withoutComments(raw)

block absolutePath:
  let pathFn = sliceProc(code, "Private Function WorkbookDllPath()", "End Function")
  doAssert "folder = ThisWorkbook.Path" in pathFn,
    "DLL path is not taken from the workbook folder"
  doAssert "folder Like \"[A-Za-z]:\\*\"" in pathFn,
    "DLL path is not required to be an absolute Windows path"
  doAssert "WorkbookDllPath = folder & DllName" in pathFn,
    "DLL path is not the workbook folder plus the DLL name"
  let run = sliceProc(code, "Public Sub RunExample()", "End Sub")
  let assignAt = run.find("dllPath = WorkbookDllPath()")
  doAssert assignAt >= 0, "RunExample does not use the workbook folder path"
  doAssert run.find("LoadLibraryExW(StrPtr(dllPath),", assignAt) >= 0,
    "RunExample does not load the workbook folder's DLL by absolute path"

block initBeforeCall:
  let run = sliceProc(code, "Public Sub RunExample()", "End Sub")
  let bindAt = run.find("Excel could not bind to")
  doAssert bindAt >= 0, "RunExample has no bind check before nimvbaInit"
  let initAt = findLine(run, "NimBridge.nimvbaInit", bindAt)
  doAssert initAt >= 0, "nimvbaInit is not called on every run"
  for line in run[bindAt ..< initAt].splitLines:
    doAssert not line.strip.startsWith("If "),
      "an If block opens between the bind check and nimvbaInit"
  doAssert run.find("NimBridge.nimAdd(", initAt) >= 0,
    "nimvbaInit is not before the first exported call"

block loadedPath:
  let run = sliceProc(code, "Public Sub RunExample()", "End Sub")
  let loadAt = run.find("LoadLibraryExW(StrPtr(dllPath),")
  doAssert loadAt >= 0, "loaded-path check has no absolute load to check"
  let cmpAt = run.find("dllModule <> GetModuleHandleW(StrPtr(dllPath))", loadAt)
  doAssert cmpAt >= 0, "loaded module is not checked against the workbook folder path"
  let nameAt = run.find("dllModule <> GetModuleHandleW(StrPtr(DllName))", cmpAt)
  doAssert nameAt >= 0, "loaded module is not checked against the DLL name"
  let raiseAt = run.find("Err.Raise", nameAt)
  doAssert raiseAt >= 0, "a mismatched loaded path does not refuse the run"
  doAssert run.find("NimBridge.nimvbaInit", raiseAt) >= 0,
    "loaded-path check must refuse before nimvbaInit"

block otherFolder:
  let run = sliceProc(code, "Public Sub RunExample()", "End Sub")
  let callAt = run.find("RefuseOtherCopies dllPath")
  doAssert callAt >= 0, "other-folder refusal is not called"
  doAssert run.find("LoadLibraryExW(", callAt) >= 0,
    "other-folder refusal must run before the DLL is loaded"
  let body = sliceProc(code, "Private Sub RefuseOtherCopies(", "End Sub")
  let compareAt = body.find("If modules(index) <> expected Then")
  doAssert compareAt >= 0, "other-folder refusal does not compare loaded modules"
  let raiseAt = body.find(
    "Err.Raise DemoError, , DllName & \" is already loaded from\"", compareAt)
  doAssert raiseAt >= 0, "other-folder refusal is not raised after the module comparison"
  let messageAt = body.find("Quit Excel completely, then reopen this workbook.", raiseAt)
  doAssert messageAt >= 0, "other-folder refusal does not tell the user to quit Excel"
  let exitAt = body.find("Exit Sub")
  doAssert exitAt < 0 or exitAt > raiseAt,
    "other-folder refusal returns before it reports the other folder"

block bookkeepingGone:
  doAssert "niminitialized" notin code.toLowerAscii,
    "nimInitialized bookkeeping is still present outside comments"
