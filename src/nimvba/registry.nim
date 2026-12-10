## nimvba/registry — the compile-time list of every `{.vbaExport.}` proc.
##
## Each `{.vbaExport.}` adds one `ExportInfo` (name, symbol, doc comment, parameters with
## their Nim and VBA types, result) to one list held in the compiler for the whole
## compilation, so exports from every module of a DLL are in it. Generators read it with
## `vbaExports()`; nothing is written to disk while exports are collected.

import std/[macros, strutils]
import nimvba/types

# ---------------------------------------------------------------------------
# Exports: resolved signature, symbol and declaration
# ---------------------------------------------------------------------------

type
  ExportForm* = enum
    ## How VBA calls an export.
    efFunction = "function" ## returns a value
    efSub = "sub"           ## returns nothing
    efMap = "map"           ## a function called once per cell, same shape back (`{.vbaMap.}`)

  ValueShape* = enum
    ## What a parameter or a result is on the VBA side.
    vsScalar = "scalar" ## a number or a Boolean, passed typed
    vsText = "text"     ## a string
    vsList = "list"     ## `seq[T]`, a Variant in VBA
    vsTable = "table"   ## `seq[seq[T]]`, a Variant in VBA
    vsCell = "cell"     ## `Cell`, a Variant in VBA

  ExportParam* = object
    ## One parameter of an export.
    name*: string
    nimType*: string  ## the type as written in the proc, e.g. an alias
    kind*: ExportType ## the resolved base type; for a list or table, of its elements
    shape*: ValueShape
    writeBack*: bool  ## a `var` parameter: the call changes the caller's variable
    default*: string  ## the default as a VBA literal, "" when there is none

  ExportInfo* = object
    ## One `{.vbaExport.}` proc: what the stub is called and what crosses.
    name*: string            ## the Nim proc's name, the name VBA calls
    symbol*: string          ## the stub's DLL symbol, `<name>_<hash8>`
    doc*: string             ## the proc's doc comment, "" when it has none
    form*: ExportForm
    params*: seq[ExportParam]
    hasResult*: bool
    resultNimType*: string   ## the result type as written; "" without a result
    resultKind*: ExportType  ## the resolved result type; meaningful when `hasResult`
    resultShape*: ValueShape ## meaningful when `hasResult`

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
# The list
# ---------------------------------------------------------------------------

var exportList {.compileTime.}: seq[ExportInfo]
var handDeclares {.compileTime.}: seq[string]

template vbaExports*(): seq[ExportInfo] =
  ## Every export seen so far in this compilation, in the order the compiler met them.
  ## Use it at compile time (a macro, a `static` block). A template, not a proc: the compiler
  ## folds a call of an argument-less compile-time proc into the value it has where the
  ## calling macro is defined.
  exportList

proc findVbaExport*(name: string): int {.compileTime.} =
  ## The index in `vbaExports()` of the export VBA would call `name` (VBA ignores case),
  ## or -1.
  for i, e in exportList:
    if cmpIgnoreCase(e.name, name) == 0:
      return i
  -1

proc addVbaExport*(e: ExportInfo) {.compileTime.} =
  ## Adds `e` to the list. `{.vbaExport.}` calls this after refusing a duplicate name.
  exportList.add e

# ---------------------------------------------------------------------------
# DLL name and declarations for generateVbaModule
# ---------------------------------------------------------------------------

var vbaModuleDllName* {.compileTime.} = "mylib.dll"
  ## The DLL name the `Declare` lines of `readVbaDecls` use; set by `setVbaDllName`.

proc setVbaDllNameImpl(name: string) {.compileTime.} =
  vbaModuleDllName = name

macro setVbaDllName*(name: static[string]): untyped =
  ## Sets the DLL filename the generated `Declare` lines name.
  setVbaDllNameImpl(name)
  result = newEmptyNode()

proc appendVbaDecl*(decl: string) {.compileTime.} =
  ## Adds a hand-written `Declare` line, for a proc exported without `{.vbaExport.}`.
  handDeclares.add decl

func declares(exports: seq[ExportInfo]; dllName: string; hand: seq[string]): seq[string] =
  for e in exports:
    result.add stubDeclare(e, dllName)
  result.add hand

template readVbaDecls*(): seq[string] =
  ## The `Declare` line of every export's stub (with `vbaModuleDllName`), then the
  ## hand-written ones. Use it at compile time; a template for the reason `vbaExports` is.
  declares(exportList, vbaModuleDllName, handDeclares)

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
