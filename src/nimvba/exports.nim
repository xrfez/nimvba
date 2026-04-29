## nimvba/exports -- the {.vbaExport.} pragma macro.
##
## Write normal Nim procs; the macro handles the DLL ABI and generates
## the matching VBA Declare statements.
##
## Supported parameter and return types:
##   Scalars (int32, float64, bool, ...)  ->  ByVal scalars, unchanged.
##   seq[T]                               ->  ByRef As Variant (1-D SAFEARRAY).
##   seq[seq[T]]                          ->  ByRef As Variant (2-D SAFEARRAY).
##   VbaVariant / VARIANT                 ->  ByVal As Variant.
##   ptr T                                ->  ByRef As LongPtr.

import std/macros
import nimvba/types
import nimvba/registry

# ---------------------------------------------------------------------------
# Compile-time type-node introspection
# ---------------------------------------------------------------------------

proc extractTypeName(typeNode: NimNode): string {.compileTime.} =
  case typeNode.kind
  of nnkIdent, nnkSym:
    typeNode.strVal
  of nnkPtrTy:
    "ptr"
  of nnkBracketExpr:
    if typeNode.len >= 1 and typeNode[0].kind in {nnkIdent, nnkSym}:
      typeNode[0].strVal
    else:
      "ptr"
  of nnkEmpty:
    "void"
  else:
    typeNode.repr

proc isSeq1D(n: NimNode): bool {.compileTime.} =
  ## seq[T] where T is not seq.
  if n.kind != nnkBracketExpr or n.len < 2:
    return false
  if n[0].kind notin {nnkIdent, nnkSym} or n[0].strVal != "seq":
    return false
  let inner = n[1]
  not (
    inner.kind == nnkBracketExpr and inner.len >= 1 and
    inner[0].kind in {nnkIdent, nnkSym} and inner[0].strVal == "seq"
  )

proc isSeq2D(n: NimNode): bool {.compileTime.} =
  ## seq[seq[T]].
  if n.kind != nnkBracketExpr or n.len < 2:
    return false
  if n[0].kind notin {nnkIdent, nnkSym} or n[0].strVal != "seq":
    return false
  let inner = n[1]
  inner.kind == nnkBracketExpr and inner.len >= 1 and inner[0].kind in {
    nnkIdent, nnkSym
  } and inner[0].strVal == "seq"

proc isVariantType(n: NimNode): bool {.compileTime.} =
  n.kind in {nnkIdent, nnkSym} and n.strVal in ["VbaVariant", "VARIANT", "variant"]

proc seqElemType(n: NimNode): NimNode {.compileTime.} =
  ## Inner T for seq[T] or seq[seq[T]].
  if n.kind == nnkBracketExpr and n.len >= 2:
    if isSeq2D(n):
      return n[1][1]
    else:
      return n[1]
  newEmptyNode()

# ---------------------------------------------------------------------------
# Parameter metadata
# ---------------------------------------------------------------------------

type
  ParamKind {.pure.} = enum
    pkScalar
    pkSeq1D
    pkSeq2D
    pkVariant
    pkString ## VbaString / BSTR — VBA passes String ByRef as BSTR*

  PMeta = object
    name: string
    kind: ParamKind
    elemType: NimNode
    origType: NimNode
    vbaParam: VbaParam

proc isStringType(n: NimNode): bool {.compileTime.} =
  ## VbaString and BSTR map to the pkString ABI path (ptr BSTR).
  n.kind in {nnkIdent, nnkSym} and n.strVal in ["VbaString", "BSTR"]

proc collectMeta(fp: NimNode): seq[PMeta] {.compileTime.} =
  for i in 1 ..< fp.len:
    let id = fp[i]
    let tn = id[id.len - 2]
    var m: PMeta
    if isSeq2D(tn):
      m.kind = pkSeq2D
      m.elemType = seqElemType(tn)
    elif isSeq1D(tn):
      m.kind = pkSeq1D
      m.elemType = seqElemType(tn)
    elif isVariantType(tn):
      m.kind = pkVariant
    elif isStringType(tn):
      m.kind = pkString
    else:
      m.kind = pkScalar
    m.origType = tn
    let vk =
      case m.kind
      of pkSeq1D, pkSeq2D, pkVariant:
        vtkVariant
      of pkString:
        vtkString
      else:
        nimTypeToVbaKind(extractTypeName(tn))
    let pb =
      case m.kind
      of pkVariant:
        pbByVal
      of pkSeq1D, pkSeq2D, pkString:
        pbByRef
      else:
        defaultPassBy(vk)
    for j in 0 ..< id.len - 2:
      m.name = id[j].strVal
      m.vbaParam = VbaParam(name: m.name, vbaType: vk, passBy: pb)
      result.add m

# ---------------------------------------------------------------------------
# The macro
# ---------------------------------------------------------------------------

macro vbaExport*(procDef: untyped): untyped =
  ## Mark a proc (or func) for DLL export and VBA Declare registration.
  ##
  ## The macro transparently rewrites the proc signature when seq[T] or
  ## seq[seq[T]] parameters/return types are present, mapping them to the
  ## SAFEARRAY-inside-Variant ABI that VBA uses.
  ##
  ## ``{.raises: [].}`` is automatically added to every exported symbol so
  ## the compiler enforces that no exception escapes the DLL boundary.
  procDef.expectKind({nnkProcDef, nnkFuncDef})

  let nameNode = procDef[0]
  let procName =
    if nameNode.kind == nnkPostfix:
      nameNode[1].strVal
    else:
      nameNode.strVal

  let fp = procDef[3]
  let retTn = fp[0]
  let metas = collectMeta(fp)

  let retIsSeq1D = isSeq1D(retTn)
  let retIsSeq2D = isSeq2D(retTn)
  let retIsVariant = isVariantType(retTn)
  let retIsString = isStringType(retTn)
  let retVbaKind =
    if retIsSeq1D or retIsSeq2D or retIsVariant:
      vtkVariant
    elif retIsString:
      vtkString
    else:
      nimTypeToVbaKind(extractTypeName(retTn))

  # Register VBA Declare
  var vbaParams: seq[VbaParam]
  for m in metas:
    vbaParams.add m.vbaParam
  let decl = buildVbaDecl(procName, vbaParams, retVbaKind, vbaModuleDllName)
  appendVbaDecl(decl)

  # Determine what transformation is needed
  var needsParamWrap = false
  for m in metas:
    if m.kind in {pkSeq1D, pkSeq2D, pkString}:
      needsParamWrap = true
      break
  let needsRetWrap = retIsSeq1D or retIsSeq2D or retIsString

  # -- Simple path: scalars/Variants only, no seq anywhere --
  if not needsParamWrap and not needsRetWrap:
    # Normalise to nnkProcDef — func semantics are irrelevant at DLL boundary.
    var ex =
      if procDef.kind == nnkProcDef:
        procDef.copyNimTree()
      else:
        var p = newNimNode(nnkProcDef)
        for i in 0 ..< procDef.len:
          p.add procDef[i].copyNimTree()
        p
    if ex[4].kind == nnkEmpty:
      ex[4] = newNimNode(nnkPragma)
    ex[4].add ident"exportc"
    ex[4].add ident"dynlib"
    ex[4].add ident"stdcall"
    ex[4].add newNimNode(nnkExprColonExpr).add(ident"raises", newNimNode(nnkBracket))
    return ex

  # -- Complex path: seq params or seq return --

  # Build ABI formal-param list
  var newFP = newNimNode(nnkFormalParams)
  if needsRetWrap or retIsVariant:
    if retIsString:
      newFP.add ident"BSTR"
    else:
      newFP.add ident"VARIANT"
  else:
    newFP.add retTn.copyNimTree()

  for m in metas:
    var idef = newNimNode(nnkIdentDefs)
    case m.kind
    of pkSeq1D, pkSeq2D:
      # seq params become ptr VARIANT at the ABI boundary.
      # sink/lent are ownership hints irrelevant at the C ABI level; drop them.
      idef.add ident(m.name & "_raw")
      idef.add newNimNode(nnkPtrTy).add(ident"VARIANT")
    of pkString:
      # VbaString / BSTR params: VBA passes String ByRef as BSTR* (ptr BSTR).
      idef.add ident(m.name & "_raw")
      idef.add newNimNode(nnkPtrTy).add(ident"BSTR")
    of pkVariant:
      idef.add ident(m.name)
      idef.add ident"VARIANT"
    of pkScalar:
      # Use the original type node.  If it is wrapped in nnkVarTy (sink T
      # desugars to that in some Nim versions) strip the wrapper so the ABI
      # signature is clean — sink is an ownership hint invisible at C level.
      let abiType =
        if m.origType.kind == nnkVarTy:
          m.origType[0].copyNimTree()
        else:
          m.origType.copyNimTree()
      idef.add ident(m.name)
      idef.add abiType
    idef.add newEmptyNode()
    newFP.add idef

  # Build unpack prefix for seq params
  var bodyPrefix = newNimNode(nnkStmtList)
  for m in metas:
    case m.kind
    of pkSeq1D:
      bodyPrefix.add newLetStmt(
        ident(m.name),
        newCall(
          newNimNode(nnkBracketExpr).add(ident"vbaUnpackSeq", m.elemType.copyNimTree()),
          ident(m.name & "_raw"),
        ),
      )
    of pkSeq2D:
      bodyPrefix.add newLetStmt(
        ident(m.name),
        newCall(
          newNimNode(nnkBracketExpr).add(ident"vbaUnpackGrid", m.elemType.copyNimTree()),
          ident(m.name & "_raw"),
        ),
      )
    of pkString:
      # Unpack ptr BSTR → VbaString (wraps a plain Nim string).
      bodyPrefix.add newLetStmt(
        ident(m.name),
        newCall(ident"VbaString", newCall(ident"vbaUnpackBstr", ident(m.name & "_raw"))),
      )
    else:
      discard

  let pragmas = newNimNode(nnkPragma)
  pragmas.add ident"exportc"
  pragmas.add ident"dynlib"
  pragmas.add ident"stdcall"
  # Enforce no-exception crossing the DLL boundary.
  pragmas.add newNimNode(nnkExprColonExpr).add(ident"raises", newNimNode(nnkBracket))

  # Case B: seq params, scalar/Variant return
  if not needsRetWrap:
    var body = newNimNode(nnkStmtList)
    for s in bodyPrefix:
      body.add s
    for s in procDef[6]:
      body.add s.copyNimTree()
    var ex = newNimNode(nnkProcDef) # always nnkProcDef at DLL boundary
    ex.add nameNode.copyNimTree()
    ex.add newEmptyNode()
    ex.add newEmptyNode()
    ex.add newFP
    ex.add pragmas
    ex.add newEmptyNode()
    ex.add body
    return ex

  # Case C: seq return -- generate _impl + exported wrapper
  let implName = ident(procName & "_nimvba_impl")
  # Always emit impl as nnkProcDef; func → proc has no semantic difference here.
  var implProc =
    if procDef.kind == nnkProcDef:
      procDef.copyNimTree()
    else:
      var p = newNimNode(nnkProcDef)
      for i in 0 ..< procDef.len:
        p.add procDef[i].copyNimTree()
      p
  implProc[0] = implName
  implProc[4] = newEmptyNode()

  var callImpl = newCall(implName)
  for m in metas:
    callImpl.add ident(m.name)

  let elemT = seqElemType(retTn)
  let packCall =
    if retIsSeq2D:
      newCall(
        newNimNode(nnkBracketExpr).add(ident"vbaPackGrid", elemT.copyNimTree()),
        callImpl,
      )
    elif retIsString:
      # VbaString return: convert distinct string → BSTR owned by VBA.
      newCall(ident"vbaPackBstr", newCall(ident"string", callImpl))
    else:
      newCall(
        newNimNode(nnkBracketExpr).add(ident"vbaPackSeq", elemT.copyNimTree()), callImpl
      )

  var wrapBody = newNimNode(nnkStmtList)
  for s in bodyPrefix:
    wrapBody.add s
  wrapBody.add newNimNode(nnkReturnStmt).add(packCall)

  var ex = newNimNode(nnkProcDef)
  ex.add nameNode.copyNimTree()
  ex.add newEmptyNode()
  ex.add newEmptyNode()
  ex.add newFP
  ex.add pragmas
  ex.add newEmptyNode()
  ex.add wrapBody

  result = newNimNode(nnkStmtList)
  result.add implProc
  result.add ex
