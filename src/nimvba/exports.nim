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
when defined(windows):
  import winim/inc/objbase
  import nimvba/abi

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

proc isTypedescOrStatic(t: NimNode): bool =
  ## A parameter the compiler makes generic only because its type is `typedesc` or `static`.
  let head =
    if t.kind == nnkBracketExpr and t.len > 0: t[0]
    else: t
  head.kind == nnkSym and (head.strVal == "typedesc" or head.strVal == "static")

proc realGeneric(procDef: NimNode): bool =
  ## A type parameter. A `typedesc` or `static` parameter is not one.
  if procDef[2].kind == nnkEmpty:
    return false
  var openCount = 0
  let formals = procDef.params
  for i in 1 ..< formals.len:
    if isTypedescOrStatic(formals[i][^2]):
      inc openCount
  procDef[2].len != openCount

proc refuse(procDef: NimNode; what, typ, reason: string) =
  error("{.vbaExport.} " & $procDef.name & ": " & what & " has type " & typ & reason &
    "; supported: " & supportedTypes(), procDef)

proc turnedOffChecks(): string =
  ## The overflow, bound or range switches that are off, comma-separated, or "".
  ## `compileOption("checks")` is false by default (float checks are off), so it does not
  ## mean `--checks:off`. `compileOption("nilChecks")` is a deprecated no-op that always
  ## returns false and warns, so nil checks cannot be queried.
  result = ""
  if not compileOption("overflowChecks"):
    result.add "--overflowChecks:off"
  if not compileOption("boundChecks"):
    if result.len > 0: result.add ", "
    result.add "--boundChecks:off"
  if not compileOption("rangeChecks"):
    if result.len > 0: result.add ", "
    result.add "--rangeChecks:off"

proc refuseUncaughtDefects(procDef: NimNode) =
  ## In a DLL the stub turns a Defect into status 3; these switches take that away.
  if appType == "lib":
    if defined(danger):
      error("{.vbaExport.} " & $procDef.name & ": -d:danger turns off the overflow and " &
        "index checks, so a bad value gives a wrong result instead of an error the stub " &
        "reports; build the DLL without it (-d:release keeps the checks)", procDef)
    let off = turnedOffChecks()
    if off.len > 0:
      let which = if ',' in off: "those switches" else: "that switch"
      let verb = if ',' in off: " turn off" else: " turns off"
      var why = off & verb & " the checks that make an overflow, an out-of-bounds index " &
        "or a range error a Defect the stub reports"
      if off == "--overflowChecks:off, --boundChecks:off, --rangeChecks:off":
        why.add " (--checks:off turns all of them off)"
      error("{.vbaExport.} " & $procDef.name & ": " & why &
        "; a bad value would be a wrong result instead. Build the DLL without " & which &
        " (-d:release keeps the checks)", procDef)
    if compileOption("panics"):
      error("{.vbaExport.} " & $procDef.name & ": --panics:on makes a Defect end the " &
        "process (Excel) instead of reaching the stub, which reports it as status 3; " &
        "build the DLL without it", procDef)

const guardedChecks = ["overflowChecks", "boundChecks", "rangeChecks", "objChecks",
  "fieldChecks", "assertions"] # the checks `-d:danger` removes

proc checksGuard(procDef: NimNode): NimNode =
  ## In a DLL, a `when` emitted beside the stub: the first of `guardedChecks` that is off at
  ## the exported proc is a compile error at its line. The compiler evaluates
  ## `compileOption` there, so it sees the switches, the config files and every `{.push.}`
  ## in effect at the proc; inside the macro it would see the global switches only. The
  ## nodes made here carry the position of the proc's name, so the error is at its line.
  if appType != "lib":
    return newEmptyNode()
  result = nnkWhenStmt.newTree()
  for check in guardedChecks:
    let message = "{.vbaExport.} " & $procDef.name & ": " & check & " is off at this proc, " &
      "so a bug it would catch gives a wrong result or ends Excel instead of status 3; an " &
      "exported proc of a DLL needs overflowChecks, boundChecks, rangeChecks, objChecks, " &
      "fieldChecks and assertions on (-d:release keeps them; -d:danger, --checks:off or a " &
      "{.push.} above the proc turns them off)"
    result.add nnkElifBranch.newTree(
      newCall(bindSym"not", newCall(bindSym"compileOption", newLit(check))),
      nnkPragma.newTree(newColonExpr(ident"error", newLit(message))))

proc parseSignature(procDef: NimNode): Signature =
  ## Reads and checks the exported proc's signature; a refusal stops the compile.
  if procDef.kind notin {nnkProcDef, nnkFuncDef}:
    error("{.vbaExport.} applies to a proc or a func", procDef)
  refuseUncaughtDefects(procDef)
  result = Signature(name: $procDef.name)
  if realGeneric(procDef):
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
      let later = if isLaterForm(ret): ": not supported yet" else: ""
      refuse(procDef, "result", ret.repr, later)
    result.hasResult = true
    result.resultType = ret
    result.resultKind = kind.get

proc baseType(t: ExportType): NimNode =
  case t
  of etInt16: bindSym"int16"
  of etInt32: bindSym"int32"
  of etInt64: bindSym"int64"
  of etInt: bindSym"int"
  of etUInt8: bindSym"uint8"
  of etFloat32: bindSym"float32"
  of etFloat64: bindSym"float64"
  of etBool: bindSym"bool"
  of etString: bindSym"string"

proc abiType(t: ExportType): NimNode =
  ## The stub's C argument type: `bool` as `int32`, text as a pointer to UTF-16 units.
  case t
  of etBool: bindSym"int32"
  of etString: nnkPtrTy.newTree(bindSym"uint16")
  else: baseType(t)

proc docComment(procDef: NimNode): string =
  ## The proc's doc comment: the comment that opens its body, "" when there is none.
  var n = procDef.body
  while true:
    case n.kind
    of nnkCommentStmt:
      return n.strVal
    of nnkStmtList, nnkStmtListExpr:
      if n.len == 0:
        return ""
      n = n[0]
    of nnkAsgn:
      n = n[1] # a typed body that is one expression is `result = <body>`
    else:
      return ""

proc exportInfo(procDef: NimNode; sig: Signature): ExportInfo =
  result = ExportInfo(name: sig.name, doc: docComment(procDef), hasResult: sig.hasResult)
  for p in sig.params:
    result.params.add ExportParam(name: p.name, nimType: p.typeNode.repr, kind: p.kind)
  if sig.hasResult:
    result.resultNimType = sig.resultType.repr
    result.resultKind = sig.resultKind
  result.symbol = symbolFor(result)

proc stub(procDef: NimNode; sig: Signature; info: ExportInfo): NimNode =
  ## `proc <symbol>(args..., result: ptr VARIANT): int32 {.exportc, dynlib, stdcall.}`:
  ## starts the runtime, reads the arguments (status 1 on failure), calls the proc and writes
  ## its result (status 2 when it raises a `CatchableError`, 3 for a Defect).
  when defined(windows):
    let output = genSym(nskParam, "result")
    let name = newLit(sig.name)
    var formals = nnkFormalParams.newTree(bindSym"int32")
    var reads = newStmtList()
    var call = newCall(procDef.name)
    for p in sig.params:
      let raw = genSym(nskParam, p.name)
      formals.add newIdentDefs(raw, abiType(p.kind))
      case p.kind
      of etBool:
        call.add newCall(p.typeNode, infix(raw, "!=", newLit(0'i32)))
      of etString:
        let text = genSym(nskVar, p.name)
        let read = bindSym"readText"
        let paramName = newLit(p.name)
        reads.add quote do:
          var `text`: string
          try:
            `text` = `read`(`raw`, `paramName`)
          except ValueError as e:
            return fail(`output`, StatusBadArgument, `name`, e.msg)
        call.add newCall(p.typeNode, text)
      else:
        call.add newCall(p.typeNode, raw)
    formals.add newIdentDefs(output, nnkPtrTy.newTree(bindSym"VARIANT"))
    let run =
      if sig.hasResult: newCall(bindSym"putResult", output, newCall(baseType(sig.resultKind), call))
      else: call
    let body = quote do:
      startNim()
      if `output` == nil:
        return StatusBadArgument
      `reads`
      try:
        `run`
        result = StatusOk
      except CatchableError as e:
        result = fail(`output`, StatusRaised, `name`, e.msg)
      except Exception as e:
        result = fail(`output`, StatusDefect, `name`, e.msg)
    result = newProc(genSym(nskProc, sig.name), body = body)
    result.params = formals
    result.addPragma newColonExpr(ident"exportc", newLit(info.symbol))
    result.addPragma ident"dynlib"
    result.addPragma ident"stdcall"
    result.addPragma newColonExpr(ident"raises", nnkBracket.newTree())
  else:
    result = newEmptyNode()

macro vbaExport*(procDef: typed): untyped =
  ## Exports an ordinary Nim proc to VBA. The proc stays as written and callable from Nim;
  ## the macro adds a stub `<name>_<hash8>` with the C signature
  ## `int32 __stdcall (<arguments>, VARIANT *result)` on Windows and adds the export to the
  ## compile-time list of `nimvba/registry` (`vbaExports`). Two exports whose names differ
  ## only in case are refused: VBA could not tell them apart. Numbers cross by value, `bool` as an `int32` (non-zero is true) and text as a
  ## pointer to a BSTR's UTF-16 data (VBA's `StrPtr`). The stub returns 0 with the value in
  ## `result`, 1 when an argument cannot be read (text that is not valid UTF-16), 2 when
  ## the proc raises a `CatchableError` (or returns text that is not valid UTF-8) and 3 when
  ## it raises a Defect (an overflow, an index out of bounds, a failed assert); on failure
  ## `result` holds the text `<proc>: <message>`. The stub starts the Nim runtime on the
  ## first call, so no start-up call is needed. Building the DLL (`--app:lib`) with
  ## `-d:danger`,
  ## `--panics:on`, `--checks:off`, `--overflowChecks:off`, `--boundChecks:off` or
  ## `--rangeChecks:off` is a compile error: each takes the Defect away from the stub.
  ## `-d:release` keeps the checks. A nil dereference, a stack overflow and `quit()` still
  ## end the process. `{.push checks: off.}` in the author's own code is not refused.
  let sig = parseSignature(procDef)
  let info = exportInfo(procDef, sig)
  let same = findVbaExport(info.name)
  if same >= 0:
    error("{.vbaExport.} " & info.name & ": another export is already named " &
      vbaExports()[same].name & " (VBA names ignore case)", procDef)
  addVbaExport(info)
  result = newStmtList(procDef, checksGuard(procDef), stub(procDef, sig, info))
