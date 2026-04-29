## nimvba/registry — declaration accumulator via temp-file channel.
##
## Because Nim pragma macros and statement macros run in separate vm instances,
## we use a temp file as a communication channel instead of a {.compileTime.}
## variable.  Each {.vbaExport.} invocation appends one VBA Declare line.
## generateVbaModule reads the channel to assemble the .bas output.

import std/macros
import std/os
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
  var content = ""
  if fileExists(path): content = readFile(path)
  if content.len == 0: return @[]
  var current = ""
  var i = 0
  while i < content.len:
    if i + SEP.len <= content.len and content[i ..< i + SEP.len] == SEP:
      var trimmed = current
      while trimmed.len > 0 and
            (trimmed[trimmed.len - 1] == '\n' or
             trimmed[trimmed.len - 1] == '\r'):
        trimmed = trimmed[0 ..< trimmed.len - 1]
      if trimmed.len > 0:
        result.add trimmed
      current = ""
      i += SEP.len
      if i < content.len and content[i] == '\n': inc i
    else:
      current.add content[i]
      inc i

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

proc buildVbaDeclParts(params: seq[VbaParam]): string =
  var parts: seq[string]
  for p in params:
    parts.add(vbaPassByStr(p.passBy) & " " & p.name & " As " & vbaTypeName(p.vbaType))
  if parts.len == 0:
    "()"
  elif parts.len == 1:
    "(" & parts[0] & ")"
  else:
    var r = "( _\n        "
    for i, p in parts:
      if i > 0: r.add ", _\n        "
      r.add p
    r.add ")"
    r

proc buildVbaDecl*(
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
