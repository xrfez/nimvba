## nimvbacheck: checks a nimvba DLL without Excel. A 64-bit Windows console program; on
## Linux it runs under Wine.
##
##   nimvbacheck <dll> [--manifest FILE]
##
## `<dll>` must be a 64-bit (x64, PE32+) DLL: the headers are read before any load, so a
## 32-bit or non-PE file is a failure in words. The manifest is `<Name>.json` beside the DLL
## unless `--manifest` names another. The DLL is loaded and every manifest `symbol` looked
## up; each export is reported `ok` or `missing`.
##
## Output: one JSON object on standard output, `{"ok": true, ...}` or `{"ok": false,
## "errors": [...]}`, where each error has `file`, `message` and, when they apply, `export`
## and `line`. Exit code 0: all good; 1: a check failed; 2: a usage error or a file that
## cannot be read.

import std/[json, options, os, strutils, widestrs]
import winim/inc/[windef, winbase]
import nimvbacheck/[manifest, pe]

const usageText = "usage: nimvbacheck <dll> [--manifest FILE]"

type
  Exit = enum
    exitOk = 0     ## all good
    exitFailed = 1 ## a check failed
    exitUsage = 2  ## a usage error or a file that cannot be read

  UsageError = object of CatchableError
    ## A command line this tool does not take, or a file it cannot read: exit 2.
    file: string ## the file it could not read, "" for the command line

  Command = object
    dll, manifest: string

  Run = object
    ## What one command found: printed as one JSON object at the end.
    output: JsonNode
    errors: seq[JsonNode]

proc fail(r: var Run; file, message: string; exportName = ""; line = 0) =
  ## Records a failed check; `message` is a whole sentence that names the file.
  let f = %*{"message": message}
  if file.len > 0:
    f["file"] = %file
  if exportName.len > 0:
    f["export"] = %exportName
  if line > 0:
    f["line"] = %line
  r.errors.add f

proc usage(message: string) {.noreturn.} =
  raise (ref UsageError)(msg: message & "; " & usageText)

proc unreadable(path, message: string) {.noreturn.} =
  raise (ref UsageError)(msg: message, file: path)

proc parseCommand(params: seq[string]): Command =
  var i = 0
  proc value(i: var int; option: string): string =
    inc i
    if i >= params.len:
      usage(option & " needs a file name")
    params[i]
  while i < params.len:
    let p = params[i]
    if p == "--manifest":
      result.manifest = value(i, p)
    elif p.startsWith("--manifest=") or p.startsWith("--manifest:"):
      result.manifest = p["--manifest=".len .. ^1]
    elif p.startsWith("-"):
      usage("unknown option " & p)
    elif result.dll.len == 0:
      result.dll = p
    else:
      usage("unexpected argument " & p)
    inc i
  if result.dll.len == 0:
    usage("no DLL given")
  if result.manifest.len == 0:
    result.manifest = result.dll.changeFileExt("json")

proc readText(path, what: string): string =
  try:
    readFile(path)
  except IOError, OSError:
    unreadable(path, path & ": cannot read the " & what & " (" &
      getCurrentExceptionMsg().strip & ")")

proc readManifest(path: string): Manifest =
  try:
    parseManifest(readText(path, "manifest"), path)
  except ManifestError as e:
    unreadable(path, e.msg)

proc loadDll(r: var Run; c: Command): HMODULE =
  ## Checks the headers, then loads the DLL; 0 when a check failed.
  let problem = dllProblem(readText(c.dll, "DLL"))
  if problem.isSome:
    r.fail(c.dll, c.dll & " is " & problem.get)
    return 0
  let path = newWideCString(absolutePath(c.dll))
  result = LoadLibraryExW(cast[LPCWSTR](toWideCString(path)), 0, LOAD_WITH_ALTERED_SEARCH_PATH)
  if result == 0:
    let code = GetLastError()
    r.fail(c.dll, c.dll & " did not load: error " & $code & ", " &
      osErrorMsg(OSErrorCode(code)).strip)

proc hasSymbol(dll: HMODULE; symbol: string): bool =
  GetProcAddress(dll, cast[LPCSTR](symbol.cstring)) != nil

proc checkExports(r: var Run; dll: HMODULE; c: Command; m: Manifest) =
  ## Every manifest symbol resolves in the DLL.
  var list = newJArray()
  for e in m.exports:
    let found = hasSymbol(dll, e.symbol)
    list.add %*{"name": e.name, "symbol": e.symbol, "status": (if found: "ok" else: "missing")}
    if not found:
      r.fail(c.dll, c.dll & " has no symbol " & e.symbol & " for export " & e.name &
        " listed in " & m.path & ": rebuild the DLL, or the manifest is not this DLL's",
        e.name)
  r.output["exports"] = list

proc runCheck(r: var Run; c: Command) =
  r.output["dll"] = %c.dll
  r.output["manifest"] = %c.manifest
  let dll = loadDll(r, c)
  if dll != 0:
    let m = readManifest(c.manifest)
    checkExports(r, dll, c, m)
    discard FreeLibrary(dll)

proc main(): Exit =
  var r = Run(output: newJObject())
  try:
    runCheck(r, parseCommand(commandLineParams()))
    result = if r.errors.len == 0: exitOk else: exitFailed
  except UsageError as e:
    r = Run(output: newJObject())
    r.fail(e.file, e.msg)
    result = exitUsage
  r.output["ok"] = %(result == exitOk)
  if r.errors.len > 0:
    r.output["errors"] = %r.errors
  stdout.writeLine($r.output)

when isMainModule:
  quit(ord(main()))
