## nimvba/exports — the `{.vbaExport.}` pragma macro.
##
## Write an ordinary Nim proc and mark it `{.vbaExport.}`. The macro checks its signature
## against the closed list of `nimvba/types` (`ExportTypes`): every parameter and the result
## must resolve to `int16`, `int32`, `int64`, `int`, `uint8`, `float32`, `float64`, `float`,
## `bool` or `string`, or the proc has no result. An alias or a `distinct` type of one of
## these resolves to its base. Anything else is a compile error at the proc's line that names
## the parameter (or "result"), its type and the supported list.

import std/[macros, options]
import nimvba/[cell, registry, types]

type
  Param = object
    name: string
    typeNode: NimNode ## the type as written, resolved by the compiler
    kind: ExportType

  Signature = object
    name: string
    params: seq[Param]
    hasResult: bool
    resultType: NimNode
    resultKind: ExportType

proc resolve(t: NimNode): Option[ExportType] =
  ## The export type `t` stands for: an alias is already resolved by the compiler, and a
  ## `distinct` type is followed to its base.
  var n = t
  while n.typeKind == ntyDistinct:
    n = n.getTypeImpl[0]
  exportTypeOf(n.typeKind)

proc isLaterForm(t: NimNode): bool =
  ## Lists, tables, cells and `var` parameters: built by a later step of the export macro.
  t.typeKind in {ntyVar, ntySequence} or sameType(t, bindSym"Cell")

proc refuse(procDef: NimNode; what, typ, reason: string) =
  error("{.vbaExport.} " & $procDef.name & ": " & what & " has type " & typ & reason &
    "; supported: " & supportedTypes(), procDef)

proc parseSignature(procDef: NimNode): Signature =
  ## Reads and checks the exported proc's signature; a refusal stops the compile.
  if procDef.kind notin {nnkProcDef, nnkFuncDef}:
    error("{.vbaExport.} applies to a proc or a func", procDef)
  result = Signature(name: $procDef.name)
  if procDef[2].kind != nnkEmpty:
    error("{.vbaExport.} " & result.name & ": a generic proc cannot be exported", procDef)
  let formals = procDef.params
  for i in 1 ..< formals.len:
    let defs = formals[i]
    for j in 0 ..< defs.len - 2:
      let sym = defs[j]
      let what = "parameter '" & $sym & "'"
      if defs[^1].kind != nnkEmpty:
        error("{.vbaExport.} " & result.name & ": " & what &
          " has a default value: not supported yet", procDef)
      let written = defs[^2]
      let kind = resolve(sym)
      if kind.isNone:
        if isLaterForm(written):
          refuse(procDef, what, written.repr, ": not supported yet")
        else:
          refuse(procDef, what, written.repr, "")
      result.params.add Param(name: $sym, typeNode: written, kind: kind.get)
  let ret = formals[0]
  if ret.kind != nnkEmpty and ret.typeKind != ntyVoid:
    let kind = resolve(ret)
    if kind.isNone:
      refuse(procDef, "result", ret.repr, "")
    result.hasResult = true
    result.resultType = ret
    result.resultKind = kind.get

proc legacyKind(t: ExportType): VbaTypeKind =
  case t
  of etInt16: vtkInteger
  of etInt32: vtkLong
  of etInt64, etInt: vtkLongLong
  of etUInt8: vtkByte
  of etFloat32: vtkSingle
  of etFloat64, etFloat: vtkDouble
  of etBool: vtkBoolean
  of etString: vtkLongPtr

macro vbaExport*(procDef: typed): untyped =
  ## Checks an exported proc's signature against the supported types and registers its
  ## VBA declaration. The proc itself stays as written.
  let sig = parseSignature(procDef)
  var params: seq[VbaParam]
  for p in sig.params:
    params.add VbaParam(name: p.name, vbaType: legacyKind(p.kind), passBy: pbByVal)
  let ret = if sig.hasResult: legacyKind(sig.resultKind) else: vtkVoid
  appendVbaDecl(buildVbaDecl(sig.name, params, ret, vbaModuleDllName))
  result = procDef
