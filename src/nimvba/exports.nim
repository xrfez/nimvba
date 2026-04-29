## nimvba/exports — the ``{.vbaExport.}`` pragma macro.
##
## When applied to a proc, this macro:
##   1. Adds ``{.exportc, dynlib, stdcall.}`` for DLL ABI compatibility.
##   2. Writes a VBA ``Declare PtrSafe`` line to the temp-file channel so
##      ``generateVbaModule`` can assemble it later.

import std/macros
import nimvba/types
import nimvba/registry

proc extractTypeName(typeNode: NimNode): string {.compileTime.} =
  case typeNode.kind
  of nnkIdent, nnkSym:
    result = typeNode.strVal
  of nnkPtrTy:
    result = "ptr"
  of nnkBracketExpr:
    result = "ptr"
  of nnkEmpty:
    result = "void"
  else:
    result = typeNode.repr

proc collectParams(formalParams: NimNode): seq[VbaParam] {.compileTime.} =
  for i in 1 ..< formalParams.len:
    let identDef = formalParams[i]
    let typeNode  = identDef[identDef.len - 2]
    let rawType   = extractTypeName(typeNode)
    let kind      = nimTypeToVbaKind(rawType)
    let passBy    = defaultPassBy(kind)
    for j in 0 ..< identDef.len - 2:
      result.add VbaParam(name: identDef[j].strVal, vbaType: kind, passBy: passBy)

macro vbaExport*(procDef: untyped): untyped =
  ## Mark a proc for DLL export and register a VBA ``Declare`` statement.
  procDef.expectKind(nnkProcDef)
  result = procDef.copyNimTree()

  # 1. Exported C symbol name
  let nameNode = result[0]
  let procName =
    if nameNode.kind == nnkPostfix: nameNode[1].strVal
    else: nameNode.strVal

  # 2. Add DLL-export pragmas
  if result[4].kind == nnkEmpty:
    result[4] = newNimNode(nnkPragma)
  result[4].add ident"exportc"
  result[4].add ident"dynlib"
  result[4].add ident"stdcall"

  # 3. Collect parameter/return info
  let formalParams = result[3]
  let params       = collectParams(formalParams)
  let retKind      = nimTypeToVbaKind(extractTypeName(formalParams[0]))

  # 4. Render and persist the VBA Declare line via file channel
  let decl = buildVbaDecl(procName, params, retKind, vbaModuleDllName)
  appendVbaDecl(decl)
