## nimvba/registry — declaration accumulator via temp-file channel.
##
## Because Nim pragma macros and statement macros run in separate vm instances,
## we use a temp file as a communication channel instead of a {.compileTime.}
## variable.  Each {.vbaExport.} invocation appends one VBA Declare line.
## generateVbaModule reads the channel to assemble the .bas output.

import std/[macros, os, strutils]
import nimvba/types

# ---------------------------------------------------------------------------
# Temp-file channel helpers — defined FIRST so macros below can use them
# ---------------------------------------------------------------------------

const SEP = "<<<NIMVBA_SEP>>>"

proc vbaChannelFile(): string {.compileTime.} =
  getTempDir() & "nimvba_decls.tmp"

proc clearVbaChannel*() {.compileTime.} =
  ## Clear the declaration channel (stale data from a previous build).
  writeFile(vbaChannelFile(), "")

proc appendVbaDecl*(decl: string) {.compileTime.} =
  ## Persist one VBA Declare line to the channel.
  let path = vbaChannelFile()
  var existing = ""
  if fileExists(path): existing = readFile(path)
  writeFile(path, existing & decl & "\n" & SEP & "\n")

proc readVbaDecls*(): seq[string] {.compileTime.} =
  ## Read all accumulated declarations from the channel.
  let path = vbaChannelFile()
  if not fileExists(path): return @[]
  let content = readFile(path)
  for part in content.split(SEP):
    let trimmed = part.strip()
    if trimmed.len > 0:
      result.add trimmed

# ---------------------------------------------------------------------------
# DLL name (compile-time state within a single macro vm)
# ---------------------------------------------------------------------------

var vbaModuleDllName* {.compileTime.} = "mylib.dll"

proc setVbaDllNameImpl(name: string) {.compileTime.} =
  vbaModuleDllName = name

macro setVbaDllName*(name: static[string]): untyped =
  ## Set the DLL filename and clear any stale declarations from previous builds.
  ## Call this before the first ``{.vbaExport.}`` definition.
  setVbaDllNameImpl(name)
  clearVbaChannel()
  result = newEmptyNode()

# ---------------------------------------------------------------------------
# Pure declaration builder (works at runtime and compileTime)
# ---------------------------------------------------------------------------

func buildVbaDeclParts(params: seq[VbaParam]): string =
  if params.len == 0:
    return "()"
  var items: seq[string]
  for p in params:
    items.add vbaPassByStr(p.passBy) & " " & p.name & " As " & vbaTypeName(p.vbaType)
  if items.len == 1:
    "(" & items[0] & ")"
  else:
    "( _\n        " & items.join(", _\n        ") & ")"

func buildVbaDecl*(
    procName: string,
    params:   seq[VbaParam],
    retKind:  VbaTypeKind,
    dllName:  string
): string =
  ## Render a single VBA ``Declare PtrSafe`` line.
  let paramList = buildVbaDeclParts(params)
  if retKind == vtkVoid:
    "Public Declare PtrSafe Sub " & procName &
      " _\n    Lib \"" & dllName & "\" " & paramList
  else:
    "Public Declare PtrSafe Function " & procName &
      " _\n    Lib \"" & dllName & "\" " & paramList &
      " As " & vbaTypeName(retKind)
