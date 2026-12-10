## nimvba/registry — the compile-time list of every exported proc (`{.vbaExport.}`,
## `{.vbaFormula.}`, `{.vbaMap.}`).
##
## Each `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}` adds one `ExportInfo` (name,
## symbol, doc comment, parameters with their Nim and VBA types, result) to one list held
## in the compiler for the whole compilation, so exports from every module of a DLL are in
## it. Generators read it with
## `vbaExports()`; nothing is written to disk while exports are collected.

import std/strutils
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
    ## One exported proc: what the stub is called and what crosses.
    name*: string            ## the Nim proc's name, the name VBA calls
    symbol*: string          ## the stub's DLL symbol, `<name>_<hash8>`
    doc*: string             ## the proc's doc comment, "" when it has none
    form*: ExportForm
    cell*: bool              ## a worksheet cell may use it: `{.vbaFormula.}` or `{.vbaMap.}`
    params*: seq[ExportParam]
    hasResult*: bool
    resultNimType*: string   ## the result type as written; "" without a result
    resultKind*: ExportType  ## the resolved result type; meaningful when `hasResult`
    resultShape*: ValueShape ## meaningful when `hasResult`

func signature*(e: ExportInfo): string =
  ## The resolved signature the symbol hash covers: the form, the name, each parameter's
  ## name, resolved type, shape, write-back and default, and, when there is a result, its
  ## type and shape. An alias of the same base type is not part of it. For example
  ## `function addInts(a: int32 scalar byval, b: int32 scalar byval): int32 scalar`.
  result = $e.form & " " & e.name & "("
  for i, p in e.params:
    if i > 0:
      result.add ", "
    result.add p.name & ": " & $p.kind & " " & $p.shape
    if p.writeBack:
      result.add " var"
    else:
      result.add " byval"
    if p.default.len > 0:
      result.add " = " & p.default
  result.add ")"
  if e.hasResult:
    result.add ": " & $e.resultKind & " " & $e.resultShape

func fnv1a32(s: string): uint32 =
  result = 2166136261'u32
  for c in s:
    result = (result xor uint32(c)) * 16777619'u32

func symbolFor*(e: ExportInfo): string =
  ## `<name>_<hash8>`: the FNV-1a hash of `signature`, 8 lower-case hex digits. Changing
  ## the form, a parameter's name, resolved type, shape, write-back or default, or the
  ## result's type or shape, changes the symbol; an alias of the same base type does not.
  e.name & "_" & toHex(fnv1a32(signature(e)), 8).toLowerAscii

# ---------------------------------------------------------------------------
# The list
# ---------------------------------------------------------------------------

var exportList {.compileTime.}: seq[ExportInfo]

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
  ## Adds `e` to the list. `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}` call this
  ## after refusing a duplicate name.
  exportList.add e
