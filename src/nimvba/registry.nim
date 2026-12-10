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
# Exports: resolved signature, symbol and declaration
# ---------------------------------------------------------------------------

type
  ExportParam* = object
    ## One parameter of an export.
    name*: string
    nimType*: string  ## the type as written in the proc, e.g. an alias
    kind*: ExportType ## the resolved base type

  ExportInfo* = object
    ## One `{.vbaExport.}` proc: what the stub is called and what crosses.
    name*: string           ## the Nim proc's name, the name VBA calls
    symbol*: string         ## the stub's DLL symbol, `<name>_<hash8>`
    doc*: string            ## the proc's doc comment, "" when it has none
    params*: seq[ExportParam]
    hasResult*: bool
    resultNimType*: string  ## the result type as written; "" without a result
    resultKind*: ExportType ## the resolved result type; meaningful when `hasResult`

func signature*(e: ExportInfo): string =
  ## The resolved signature the symbol hash covers, e.g. `addInts(a: int32, b: int32): int32`.
  result = e.name & "("
  for i, p in e.params:
    if i > 0:
      result.add ", "
    result.add p.name & ": " & $p.kind
  result.add ")"
  if e.hasResult:
    result.add ": " & $e.resultKind

func fnv1a32(s: string): uint32 =
  result = 2166136261'u32
  for c in s:
    result = (result xor uint32(c)) * 16777619'u32

func symbolFor*(e: ExportInfo): string =
  ## `<name>_<hash8>`: the FNV-1a hash of the resolved signature, 8 lower-case hex digits.
  ## Changing a parameter's name or resolved type, or the result type, changes the symbol;
  ## an alias of the same base type does not.
  e.name & "_" & toHex(fnv1a32(signature(e)), 8).toLowerAscii

func stubDeclare*(e: ExportInfo; dllName: string): string =
  ## The VBA `Declare` of the stub: the arguments, then `result` ByRef As Variant, returning
  ## the status As Long.
  result = "Public Declare PtrSafe Function " & e.name & " _\n    Lib \"" & dllName &
    "\" Alias \"" & e.symbol & "\" ( _\n"
  for p in e.params:
    result.add "        ByVal " & p.name & " As " & ExportTypes[p.kind].declareType & ", _\n"
  result.add "        ByRef result As Variant) As Long"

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
    procName: string;
    params: seq[VbaParam];
    retKind: VbaTypeKind;
    dllName: string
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
