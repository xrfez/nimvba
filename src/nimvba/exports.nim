## nimvba/exports — the `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}` pragma macros.
##
## Write an ordinary Nim proc and mark it `{.vbaExport.}` (VBA code only) or
## `{.vbaFormula.}` (VBA code and worksheet cells). The macro checks its signature
## against the closed list of `nimvba/types` (`ExportTypes`): every parameter and the result
## must resolve to `int16`, `int32`, `int64`, `int`, `uint8`, `float32`, `float64`, `float`,
## `bool` or `string`, or the proc has no result. A parameter or the result may also be a
## `Cell`, a list `seq[T]` or a table `seq[seq[T]]` of those types or of `Cell`; such a
## parameter may be `var`, and the call then replaces the caller's Variant with its new value.
## `{.vbaFormula.}` refuses a `var` parameter and a proc with no result.
## Use one export pragma per proc. For a generic proc, export one proc for each concrete
## type, each with its own VBA name.
## A literal default on a number, `bool` or `string` parameter is recorded as a VBA literal
## (the parameter is `Optional` in VBA). A number must be finite in the parameter's type.
## Any other default is a compile error. An alias or a `distinct`
## type of one of these resolves to its base. Anything else is a compile error at the proc's
## line that names the parameter (or "result"), its type and the supported list.

import std/[compilesettings, macros, options, strutils]
import nimvba/[cell, codegen, excelnames, registry, types]
when defined(windows):
  import winim/inc/objbase
  import nimvba/[abi, builtins, marshal]

type
  Param = object
    name: string
    written: string ## the type as written, `var` included
    typeNode: NimNode
      ## the type the proc takes, `var` removed, as the compiler resolved it
    kind: ExportType ## the resolved type; for a list or table, of its elements
    shape: ValueShape
    retype: bool ## a `distinct` type was followed to `kind`: the stub converts
    writeBack: bool
    default: string ## the default as a VBA literal, "" when there is none

  Signature = object
    name: string
    params: seq[Param]
    hasResult: bool
    resultType: NimNode
    resultKind: ExportType
    resultShape: ValueShape
    resultRetype: bool

  Crossing = object
    ## What a type is on the VBA side: its resolved (element) type and its shape.
    kind: ExportType
    shape: ValueShape
    retype: bool ## a `distinct` type was followed

const supportedForms = ", and seq[T] and seq[seq[T]] of those"

proc elementKind(t: NimNode, retype: var bool): Option[ExportType] =
  ## The export type `t` stands for: an alias is already resolved by the compiler, and a
  ## `distinct` type is followed to its base. `Cell` is recognised by its type.
  var n = t
  while n.typeKind == ntyDistinct:
    n = n.getTypeImpl[0]
    retype = true
  if sameType(n, bindSym"Cell"):
    some(etCell)
  else:
    exportTypeOf(n.typeKind)

proc crossing(t: NimNode): Option[Crossing] =
  ## The kind and shape of `t`, none when it does not cross: a scalar, text or `Cell`, a
  ## `seq` of one of those (a list) or a `seq` of such a `seq` (a table).
  var retype = false
  var shape = vsScalar
  var elem = t
  if t.typeKind == ntySequence:
    elem = t.getTypeImpl[1]
    shape = vsList
    if elem.typeKind == ntySequence:
      elem = elem.getTypeImpl[1]
      shape = vsTable
  let kind = elementKind(elem, retype)
  if kind.isNone:
    return none(Crossing)
  if shape == vsScalar:
    if kind.get == etString:
      shape = vsText
    elif kind.get == etCell:
      shape = vsCell
  some(Crossing(kind: kind.get, shape: shape, retype: retype))

proc isTypedescOrStatic(t: NimNode): bool =
  ## A parameter the compiler makes generic only because its type is `typedesc` or `static`.
  let head =
    if t.kind == nnkBracketExpr and t.len > 0:
      t[0]
    else:
      t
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

proc refuse(procDef: NimNode, pragma, what, typ, reason: string) =
  error(
    pragma & " " & $procDef.name & ": " & what & " has type " & typ & reason &
      "; supported: " & supportedTypes() & supportedForms,
    procDef,
  )

proc refuseUncaughtDefects(procDef: NimNode, pragma: string) =
  ## In a DLL the stub turns a Defect into status 3. These three switches are global and
  ## make a Defect end the process before it reaches the stub. `--panics:on` defines
  ## `nimPanics`, so one test covers both.
  if appType == "lib" and (defined(nimPanics) or compileOption("exceptions", "quirky")):
    error(
      pragma & " " & $procDef.name & ": --panics:on, -d:nimPanics or " &
        "--exceptions:quirky makes a Defect end the process (Excel) instead of reaching the " &
        "stub, which reports it as status 3; build the DLL without it",
      procDef,
    )

const guardedChecks = [
  "overflowChecks", "boundChecks", "rangeChecks", "objChecks", "fieldChecks",
  "assertions",
] # the checks `-d:danger` removes

proc checksGuard(procDef: NimNode, pragma: string): NimNode =
  ## In a DLL, a `when` emitted beside the stub: the first of `guardedChecks` that is off at
  ## the exported proc is a compile error at its line. The compiler evaluates
  ## `compileOption` there, so it sees the switches, the config files and every `{.push.}`
  ## in effect at the proc; inside the macro it would see the global switches only. The
  ## nodes made here carry the position of the proc's name, so the error is at its line.
  if appType != "lib":
    return newEmptyNode()
  result = nnkWhenStmt.newTree()
  for check in guardedChecks:
    let message =
      pragma & " " & $procDef.name & ": " & check & " is off at this proc, " &
      "so a bug it would catch gives a wrong result or ends Excel instead of status 3; an " &
      "exported proc of a DLL needs overflowChecks, boundChecks, rangeChecks, objChecks, " &
      "fieldChecks and assertions on (-d:release keeps them; -d:danger, --checks:off or a " &
      "{.push.} above the proc turns them off)"
    result.add nnkElifBranch.newTree(
      newCall(bindSym"not", newCall(bindSym"compileOption", newLit(check))),
      nnkPragma.newTree(newColonExpr(ident"error", newLit(message))),
    )

const exactWhole = 9007199254740992'i64 # 2^53: beyond it a VBA number literal is rounded

proc vbaLiteral(
    procDef: NimNode, pragma, what: string, kind: ExportType, value: NimNode
): string =
  ## The VBA literal of the literal default `value` of a `kind` parameter; anything else is
  ## a compile error at the proc's line.
  proc refuseDefault(why: string) =
    error(
      pragma & " " & $procDef.name & ": " & what & " has the default " & value.repr &
        ": " & why,
      procDef,
    )

  var n = value
  while n.kind in {nnkHiddenStdConv, nnkHiddenSubConv, nnkConv} and n.len == 2:
    n = n[1]
  case n.kind
  of nnkIntLit .. nnkUInt64Lit:
    if kind in {etFloat32, etFloat64}:
      result = $n.intVal
    elif kind in {etInt64, etInt} and (n.intVal > exactWhole or n.intVal < -exactWhole):
      refuseDefault("VBA has no exact literal for a whole number beyond 2^53")
    elif kind notin {etInt16, etInt32, etInt64, etInt, etUInt8}:
      refuseDefault("a default must be a literal of the parameter's type")
    else:
      result = $n.intVal
  of nnkFloatLit .. nnkFloat64Lit:
    # The first Double that rounds to infinity as a Single. Compared, not converted:
    # Nim 2.2.0 does not narrow a float32 while it compiles.
    const singleLimit = 3.4028235677973366e38
    let x = n.floatVal
    if x != x or x == Inf or x == NegInf or (
      kind == etFloat32 and abs(x) >= singleLimit
    ):
      refuseDefault("VBA has no literal for a number that is not finite")
    result =
      if kind == etFloat32:
        $float32(x)
      else:
        $x
    if result.endsWith(".0"):
      result.setLen(result.len - 2)
    result = result.replace("e", "E")
  of nnkStrLit .. nnkTripleStrLit:
    result = "\""
    for ch in n.strVal:
      if ch notin {' ' .. '~'}:
        refuseDefault("a text default must be printable ASCII, as the VBA module is")
      if ch == '"':
        result.add "\"\""
      else:
        result.add ch
    result.add "\""
  of nnkIdent, nnkSym:
    if kind == etBool and n.strVal in ["true", "false"]:
      result = if n.strVal == "true": "True" else: "False"
    else:
      refuseDefault("a default must be a literal: a number, true, false or a string")
  else:
    refuseDefault("a default must be a literal: a number, true, false or a string")

proc parseParam(procDef: NimNode, pragma: string, sym, defs: NimNode): Param =
  ## One parameter, checked; a refusal stops the compile.
  let what = "parameter '" & $sym & "'"
  var t = sym.getTypeInst
  let written =
    if defs[^2].kind != nnkEmpty:
      defs[^2].repr
    else:
      t.repr
  let writeBack = t.kind == nnkVarTy
  if writeBack:
    t = t[0]
  let c = crossing(t)
  if c.isNone:
    refuse(procDef, pragma, what, written, "")
  if writeBack and c.get.shape notin {vsList, vsTable, vsCell}:
    error(
      pragma & " " & $procDef.name & ": " & what & " has type " & written &
        ": var is supported on a seq[T], seq[seq[T]] or Cell parameter, whose new value " &
        "replaces the caller's Variant",
      procDef,
    )
  var default = ""
  if defs[^1].kind != nnkEmpty:
    if writeBack or c.get.shape notin {vsScalar, vsText}:
      error(
        pragma & " " & $procDef.name & ": " & what & " has a default value: a " &
          "default is supported only on a number, bool or string parameter",
        procDef,
      )
    default = vbaLiteral(procDef, pragma, what, c.get.kind, defs[^1])
  Param(
    name: $sym,
    written: written,
    typeNode: t,
    kind: c.get.kind,
    shape: c.get.shape,
    retype: c.get.retype,
    writeBack: writeBack,
    default: default,
  )

proc checkedExportName(procDef: NimNode, pragma: string): string =
  if procDef.kind notin {nnkProcDef, nnkFuncDef}:
    if procDef.kind == nnkStmtList:
      # An inner typed export pragma returns a statement list with its registered proc.
      for node in procDef:
        if node.kind in {nnkProcDef, nnkFuncDef} and findVbaExport($node.name) >= 0:
          error(
            "a proc takes one of vbaExport, vbaFormula and vbaMap. " &
              "vbaFormula already serves VBA code too.",
            node,
          )
    error(pragma & " applies to a proc or a func", procDef)
  refuseUncaughtDefects(procDef, pragma)
  result = $procDef.name
  if realGeneric(procDef):
    error(
      pragma & " " & result & ": a generic proc cannot be exported. " &
        "Export one proc for each concrete type.",
      procDef,
    )

proc parseSignature(procDef: NimNode, pragma: string): Signature =
  ## Reads and checks the exported proc's signature; a refusal stops the compile.
  result = Signature(name: checkedExportName(procDef, pragma))
  let formals = procDef.params
  var optional = ""
  for i in 1 ..< formals.len:
    let defs = formals[i]
    for j in 0 ..< defs.len - 2:
      let p = parseParam(procDef, pragma, defs[j], defs)
      if p.default.len > 0:
        optional = p.name
      elif optional.len > 0:
        error(
          pragma & " " & result.name & ": parameter '" & p.name & "' has no default " &
            "value but follows '" & optional &
            "', which has one; VBA's Optional parameters " & "come last",
          procDef,
        )
      result.params.add p
  let ret = formals[0]
  if ret.kind != nnkEmpty and ret.typeKind != ntyVoid:
    let c = crossing(ret)
    if c.isNone:
      refuse(procDef, pragma, "result", ret.repr, "")
    result.hasResult = true
    result.resultType = ret
    result.resultKind = c.get.kind
    result.resultShape = c.get.shape
    result.resultRetype = c.get.retype

when defined(windows):
  proc elementNode(t: ExportType): NimNode =
    case t
    of etInt16:
      bindSym"int16"
    of etInt32:
      bindSym"int32"
    of etInt64:
      bindSym"int64"
    of etInt:
      bindSym"int"
    of etUInt8:
      bindSym"uint8"
    of etFloat32:
      bindSym"float32"
    of etFloat64:
      bindSym"float64"
    of etBool:
      bindSym"bool"
    of etString:
      bindSym"string"
    of etCell:
      bindSym"Cell"

  proc baseNode(kind: ExportType, shape: ValueShape): NimNode =
    ## The type marshal.nim reads and writes for `kind` and `shape`: aliases and `distinct`
    ## types resolved.
    case shape
    of vsList:
      nnkBracketExpr.newTree(bindSym"seq", elementNode(kind))
    of vsTable:
      nnkBracketExpr.newTree(
        bindSym"seq", nnkBracketExpr.newTree(bindSym"seq", elementNode(kind))
      )
    else:
      elementNode(kind)

  proc elementOf(t: NimNode, shape: ValueShape): NimNode =
    ## The element type of the list or table type `t`, as the proc writes it.
    result = t.getTypeImpl[1]
    if shape == vsTable:
      result = result.getTypeImpl[1]

  proc retypeList[D, S](s: seq[S]): seq[D] =
    ## `s` with every element converted to `D`: between a `distinct` type and its base.
    result = newSeqOfCap[D](s.len)
    for x in s:
      result.add D(x)

  proc retypeTable[D, S](s: seq[seq[S]]): seq[seq[D]] =
    result = newSeqOfCap[seq[D]](s.len)
    for row in s:
      result.add retypeList[D, S](row)

  proc fromProc(
      value, t: NimNode, kind: ExportType, shape: ValueShape, retype: bool
  ): NimNode =
    ## `value`, of the proc's type `t`, converted to the base type marshal.nim writes.
    if not retype:
      return value
    let base = elementNode(kind)
    case shape
    of vsList:
      newCall(
        nnkBracketExpr.newTree(bindSym"retypeList", base, elementOf(t, vsList)), value
      )
    of vsTable:
      newCall(
        nnkBracketExpr.newTree(bindSym"retypeTable", base, elementOf(t, vsTable)), value
      )
    else:
      newCall(base, value)

  proc toProc(value: NimNode, p: Param): NimNode =
    ## `value`, of the base type, converted to the type the proc takes.
    if not p.retype:
      return value
    let base = elementNode(p.kind)
    case p.shape
    of vsList:
      newCall(
        nnkBracketExpr.newTree(bindSym"retypeList", elementOf(p.typeNode, vsList), base),
        value,
      )
    of vsTable:
      newCall(
        nnkBracketExpr.newTree(
          bindSym"retypeTable", elementOf(p.typeNode, vsTable), base
        ),
        value,
      )
    else:
      newCall(p.typeNode, value)

  proc abiType(p: Param): NimNode =
    ## The stub's C argument type: `bool` as `int32`, text as a pointer to UTF-16 units, a
    ## list, table or `Cell` as a pointer to the caller's Variant.
    case p.shape
    of vsList, vsTable, vsCell:
      nnkPtrTy.newTree(bindSym"VARIANT")
    of vsText:
      nnkPtrTy.newTree(bindSym"uint16")
    else:
      if p.kind == etBool:
        bindSym"int32"
      else:
        elementNode(p.kind)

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

proc exportInfo(procDef: NimNode, sig: Signature): ExportInfo =
  result = ExportInfo(
    name: sig.name,
    doc: docComment(procDef),
    hasResult: sig.hasResult,
    form: if sig.hasResult: efFunction else: efSub,
  )
  for p in sig.params:
    result.params.add ExportParam(
      name: p.name,
      nimType: p.written,
      kind: p.kind,
      shape: p.shape,
      writeBack: p.writeBack,
      default: p.default,
    )
  if sig.hasResult:
    result.resultNimType = sig.resultType.repr
    result.resultKind = sig.resultKind
    result.resultShape = sig.resultShape
  result.symbol = symbolFor(result)

proc register(procDef: NimNode, info: ExportInfo, pragma: string) =
  ## Adds the export to the list after refusing a name VBA could not tell apart, and
  ## rewrites the generated files.
  let same = findVbaExport(info.name)
  if same >= 0:
    error(
      pragma & " " & info.name & ": another export is already named " &
        vbaExports()[same].name & " (VBA names ignore case). " &
        "VBA has no overloads. Rename one of the procs.",
      procDef,
    )
  addVbaExport(info)
  if vbaExports().len == 1 and
      querySetting(command).toLowerAscii in
      ["c", "cpp", "objc", "compile", "cc", "compiletoc", "compiletocpp"]:
    if appType == "lib":
      when not defined(windows):
        warning(
          "This library targets " & hostOS &
            ". VBA loads a Windows DLL. See docs/guide/getting-started.md, " &
            "\"Build the DLL\", for the config.nims that builds one.",
          procDef,
        )
    elif querySetting(outFile).toLowerAscii.endsWith(".dll"):
      warning(
        "The output name ends in .dll. Add --app:lib to build a library for VBA.",
        procDef,
      )
  writeVbaFiles(procDef, pragma)

proc stub(procDef: NimNode, sig: Signature, info: ExportInfo): NimNode =
  ## `proc <symbol>(args..., result: ptr VARIANT): int32 {.exportc, dynlib, stdcall.}`:
  ## starts the runtime (status 3 with `--noMain` when the call comes from the thread that
  ## is starting it; without `--noMain` that call runs normally),
  ## reads the arguments (status 1 when one could not be used), calls the proc and writes its
  ## result or write-back (status 2 when that fails or the proc raises, 3 for a bug Nim
  ## detected). A list, table or `Cell` is read
  ## with marshal.nim's `read`, which borrows the caller's Variant and never changes it.
  when defined(windows):
    let output = genSym(nskParam, "result")
    let name = newLit(sig.name)
    var formals = nnkFormalParams.newTree(bindSym"int32")
    var reads = newStmtList()
    var writeBacks = newStmtList()
    var commits = newStmtList()
    var call = newCall(procDef.name)
    for p in sig.params:
      let raw = genSym(nskParam, p.name)
      let paramName = newLit(p.name)
      formals.add newIdentDefs(raw, abiType(p))
      case p.shape
      of vsList, vsTable, vsCell:
        let value = genSym(if p.writeBack: nskVar else: nskLet, p.name)
        let base = baseNode(p.kind, p.shape)
        let readCall =
          toProc(newCall(nnkBracketExpr.newTree(bindSym"read", base), raw), p)
        let declare = if p.writeBack: nnkVarSection else: nnkLetSection
        reads.add declare.newTree(
          newIdentDefs(
            value,
            newEmptyNode(),
            quote do:
              try:
                `readCall`
              except CatchableError as e:
                return
                  fail(`output`, StatusBadArgument, `name`, `paramName` & ": " & e.msg),
          )
        )
        call.add value
        if p.writeBack:
          # Every replacement is built and checked before the first is swapped in.
          let replacement = genSym(nskVar, p.name & "New")
          let built = fromProc(value, p.typeNode, p.kind, p.shape, p.retype)
          let prepare =
            newCall(nnkBracketExpr.newTree(bindSym"prepare", base), raw, built)
          writeBacks.add quote do:
            var `replacement` =
              try:
                `prepare`
              except CatchableError as e:
                return fail(`output`, StatusRaised, `name`, `paramName` & ": " & e.msg)
          commits.add newCall(bindSym"commit", replacement)
      of vsText:
        let text = genSym(nskVar, p.name)
        let read = bindSym"readText"
        reads.add quote do:
          var `text`: string
          try:
            `text` = `read`(`raw`, `paramName`)
          except ValueError as e:
            return fail(`output`, StatusBadArgument, `name`, e.msg)
        call.add toProc(text, p)
      of vsScalar:
        if p.kind == etBool:
          call.add newCall(p.typeNode, infix(raw, "!=", newLit(0'i32)))
        else:
          call.add newCall(p.typeNode, raw)
    formals.add newIdentDefs(output, nnkPtrTy.newTree(bindSym"VARIANT"))
    var run = call
    if sig.hasResult and sig.resultShape in {vsList, vsTable, vsCell}:
      let base = baseNode(sig.resultKind, sig.resultShape)
      run = newCall(
        nnkBracketExpr.newTree(bindSym"write", base),
        output,
        fromProc(
          call, sig.resultType, sig.resultKind, sig.resultShape, sig.resultRetype
        ),
      )
    elif sig.hasResult:
      var value = call
      if sig.resultRetype:
        value = newCall(elementNode(sig.resultKind), call)
      elif sig.resultKind == etInt:
        value = newCall(bindSym"int64", call)
      run = newCall(bindSym"putResult", output, value)
    let body = quote:
      let started = startNim()
      if `output` == nil:
        return StatusBadArgument
      if not started:
        return
          fail(`output`, StatusDefect, `name`, "called while the library is starting")
      try:
        `reads`
        `run`
        `writeBacks`
        `commits`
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

proc refuseCellName(procDef: NimNode, name, pragma: string) =
  ## A function a cell may use cannot take the name of one of Excel's own, nor `r`, `c` or
  ## `rc`, which Excel reads in a cell as a reference, nor an Excel 4.0 macro function name
  ## that Excel refuses in a cell formula (`step`, `run`, `error`, ...;
  ## `excelnames.isRefusedMacroName`).
  if name.toLowerAscii in ["r", "c", "rc"]:
    error(
      pragma & " '" & name & "' is a cell reference in Excel; rename the proc", procDef
    )
  if isRefusedMacroName(name):
    error(
      pragma & " '" & name & "': Excel refuses this name in a cell formula; rename " &
        "the proc",
      procDef,
    )
  if isExcelFunction(name):
    error(
      pragma & " " & name & ": in a cell Excel would use its own function of that " &
        "name; rename the proc",
      procDef,
    )

proc exportProc(procDef: NimNode, pragma: string, cell: bool): NimNode =
  ## What `{.vbaExport.}` and `{.vbaFormula.}` do, each under its own name in messages;
  ## `cell` says whether a worksheet cell may use the function.
  let sig = parseSignature(procDef, pragma)
  if cell:
    refuseCellName(procDef, sig.name, pragma)
    for p in sig.params:
      if p.writeBack:
        error(
          pragma & " " & sig.name & ": parameter '" & p.name & "' is var, but a formula " &
            "cannot change its arguments; use vbaExport",
          procDef,
        )
    if not sig.hasResult:
      error(
        pragma & " " & sig.name & ": the proc has no result, but a formula must return " &
          "a value; use vbaExport",
        procDef,
      )
  var info = exportInfo(procDef, sig)
  info.cell = cell
  register(procDef, info, pragma)
  result = newStmtList(procDef, checksGuard(procDef, pragma), stub(procDef, sig, info))

macro vbaExport*(procDef: typed): untyped =
  ## Exports a Nim proc or func for calls from VBA code only.
  ##
  ## You can still call it from Nim.
  ## VBA gets a `Function` if the proc returns a value and a `Sub` otherwise.
  ## A worksheet cell that calls the function gets `#VALUE!`, even through another
  ## VBA function. Use `vbaFormula` to allow calls from a cell.
  ##
  ## Use these types for parameters and results. In a list or table, `T` can be
  ## any number type in the table, `bool`, `string` or `Cell`.
  ##
  ## | Nim | What VBA passes |
  ## | --- | --- |
  ## | `int16` | `Integer` |
  ## | `int32` | `Long` |
  ## | `int64`, `int` | `LongLong` |
  ## | `uint8` | `Byte` |
  ## | `float32` | `Single` |
  ## | `float64`, `float` | `Double` |
  ## | `bool` | `Boolean` |
  ## | `string` | `String` |
  ## | `Cell` | `Variant` holding one value |
  ## | `seq[T]` | `Variant` holding one value, a list, a row or a column |
  ## | `seq[seq[T]]` | `Variant` holding one value, a list as one row, or a table |
  ##
  ## A list comes back as a 1-based array and a table as a rectangular 1-based
  ## array with two dimensions. Aliases and `distinct` scalar or element types
  ## use their base type. The compiler rejects unsupported types, generic procs
  ## and duplicate export names, ignoring case. It also rejects a proc or parameter
  ## named like a VBA keyword (`next`) or a cell reference (`tax2`).
  ##
  ## A list or table of numbers accepts numbers, dates and currency only. Any other
  ## cell, Empty included, fails the call with error 20003. For a list or table the
  ## message names the row and column, for one value it says `the value`.
  ##
  ## Use `var` only on a `Cell`, list or table to replace the caller's `Variant`.
  ## If the proc raises or any replacement fails, all the variables keep their
  ## old values. If you pass the same variable twice, the last write wins.
  ##
  ## Parameters with defaults become `Optional` in VBA and must come last. Only
  ## numbers, `bool` and `string` take defaults. Use a literal number, `true`,
  ## `false` or a printable ASCII string. Floating-point defaults must be finite
  ## in the parameter's type.
  ## Integer defaults must be between -2^53 and 2^53 inclusive.
  ##
  ## If your proc raises, VBA gets error 20003 with `<proc>: <message>`, even for
  ## a `Defect` such as an index out of bounds. Build the DLL with `-d:release`
  ## to keep the required checks. The compiler rejects `-d:danger`, `--panics:on`,
  ## `-d:nimPanics` and `--exceptions:quirky`. Keep overflow, bounds, range,
  ## object and field checks and assertions on at the exported proc.
  ##
  ## An unhandled exception in top-level code or running out of memory ends Office.
  ## Load files and settings inside the proc so VBA can handle a failure.
  ## Check sizes read from cells before allocating memory.
  exportProc(procDef, "{.vbaExport.}", cell = false)

macro vbaFormula*(procDef: typed): untyped =
  ## Makes a Nim proc or func callable from both VBA and an Excel worksheet cell.
  ##
  ## Use the parameter types, result types and defaults listed under `vbaExport`.
  ## The same error and DLL rules apply. In a worksheet cell, a failed call shows
  ## `#VALUE!`. A formula must return a value and cannot take `var` parameters.
  ##
  ## Beyond the names `vbaExport` refuses, choose a name other than an Excel worksheet
  ## function, `r`, `c`, `rc` or an Excel 4.0 macro name that Excel refuses in formulas,
  ## such as `step`, `run` or `error`. The compiler checks these names without regard to
  ## case.
  exportProc(procDef, "{.vbaFormula.}", cell = true)

proc mapSignature(procDef: NimNode): ExportInfo =
  ## The list entry of a `{.vbaMap.}` proc; any signature but the two accepted ones is a
  ## compile error at the proc's line that shows them.
  const accepted =
    "a per-cell proc takes and returns one Cell or one float64: " &
    "proc f(c: Cell): Cell or proc f(x: float64): float64"
  let name = checkedExportName(procDef, "{.vbaMap.}")
  refuseCellName(procDef, name, "{.vbaMap.}")
  let formals = procDef.params
  var params: seq[NimNode]
  for i in 1 ..< formals.len:
    for j in 0 ..< formals[i].len - 2:
      params.add formals[i][j]
      if formals[i][^1].kind != nnkEmpty:
        error(
          "{.vbaMap.} " & name & ": parameter '" & $formals[i][j] & "' has a default " &
            "value; " & accepted,
          procDef,
        )
  if params.len != 1:
    error(
      "{.vbaMap.} " & name & ": takes " & $params.len & " parameters; " & accepted,
      procDef,
    )
  let t = params[0].getTypeInst
  if t.kind == nnkVarTy:
    error(
      "{.vbaMap.} " & name & ": parameter '" & $params[0] & "' is var, but a per-cell " &
        "proc returns its new cell; " & accepted,
      procDef,
    )
  let ret = formals[0]
  let arg = crossing(t)
  let res =
    if ret.kind == nnkEmpty:
      none(Crossing)
    else:
      crossing(ret)
  if arg.isNone or res.isNone or arg.get.retype or res.get.retype or
      arg.get.kind != res.get.kind or arg.get.kind notin {etCell, etFloat64} or
      arg.get.shape notin {vsScalar, vsCell}:
    let shown =
      "(" & $params[0] & ": " & t.repr & ")" &
      (if ret.kind == nnkEmpty: "" else: ": " & ret.repr)
    error(
      "{.vbaMap.} " & name & shown & " cannot be a per-cell proc; " & accepted, procDef
    )
  result = ExportInfo(
    name: name,
    doc: docComment(procDef),
    form: efMap,
    hasResult: true,
    resultNimType: ret.repr,
    resultKind: arg.get.kind,
    resultShape: vsCell,
    cell: true,
  )
  result.params.add ExportParam(
    name: $params[0], nimType: t.repr, kind: arg.get.kind, shape: vsCell
  )
  result.symbol = symbolFor(result)

when defined(windows):
  template mapCallback(T: untyped, fn: typed): untyped =
    ## Adapt the calling convention only when the mapper cannot take the original proc.
    when fn is (proc(value: T): T {.nimcall.}):
      fn
    else:
      (
        proc(value: T): T {.nimcall.} =
          fn(value)
      )

proc mapStub(procDef: NimNode, info: ExportInfo): NimNode =
  ## `proc <symbol>(cells, result: ptr VARIANT): int32 {.exportc, dynlib, stdcall.}`: the
  ## stub shape of `stub`, calling the proc once per cell through marshal.nim's
  ## `mapCells` or `mapNumbers`.
  when defined(windows):
    let output = genSym(nskParam, "result")
    let raw = genSym(nskParam, info.params[0].name)
    let name = newLit(info.name)
    let paramName = newLit(info.params[0].name)
    let fn = procDef.name
    let map = newCall(
      if info.resultKind == etCell:
        bindSym"mapCells"
      else:
        bindSym"mapNumbers",
      raw,
      output,
      newCall(bindSym"mapCallback", elementNode(info.resultKind), fn),
    )
    let body = quote:
      let started = startNim()
      if `output` == nil:
        return StatusBadArgument
      if not started:
        return
          fail(`output`, StatusDefect, `name`, "called while the library is starting")
      try:
        try:
          `map`
        except MarshalError as e:
          return fail(`output`, StatusBadArgument, `name`, `paramName` & ": " & e.msg)
        result = StatusOk
      except CatchableError as e:
        result = fail(`output`, StatusRaised, `name`, e.msg)
      except Exception as e:
        result = fail(`output`, StatusDefect, `name`, e.msg)
    result = newProc(genSym(nskProc, info.name), body = body)
    result.params = nnkFormalParams.newTree(
      bindSym"int32",
      newIdentDefs(raw, nnkPtrTy.newTree(bindSym"VARIANT")),
      newIdentDefs(output, nnkPtrTy.newTree(bindSym"VARIANT")),
    )
    result.addPragma newColonExpr(ident"exportc", newLit(info.symbol))
    result.addPragma ident"dynlib"
    result.addPragma ident"stdcall"
    result.addPragma newColonExpr(ident"raises", nnkBracket.newTree())
  else:
    result = newEmptyNode()

macro vbaMap*(procDef: typed): untyped =
  ## Applies a Nim proc or func to one value, a list or a table from VBA or a worksheet.
  ##
  ## Pass a `Variant` such as a range's `Value2`. The result has the same shape.
  ## An array result is a new 1-based array of Variants. The input array is not
  ## copied, so this form suits very big ranges.
  ##
  ## With `proc f(c: Cell): Cell`, your proc runs once for each cell, including
  ## empty cells and errors.
  ##
  ## With `proc f(x: float64): float64`, it runs once for each cell that counts
  ## as a number under `toNumber`. Finite numbers keep their values. Empty counts
  ## as 0, true as 1 and false as 0. Plain decimal text counts if it converts
  ## to a finite number.
  ##
  ## The numeric form passes worksheet errors through unchanged. Other inputs that
  ## cannot be converted give `#VALUE!`. A non-finite result gives `#NUM!`.
  ## These errors affect only that cell. An unreadable value such as `Null` or an
  ## object fails the whole call.
  ##
  ## If your proc raises, the whole call fails with VBA error 20003. The message is
  ## `<proc>: the value: <message>` for one value and
  ## `<proc>: row R, column C: <message>` for an array, counting from 1. In a worksheet
  ## cell, a failed call shows `#VALUE!`.
  ##
  ## The compiler rejects other signatures, `var` parameters and defaults.
  ## Calling-convention pragmas such as `inline` and `cdecl` are allowed.
  ## Follow the naming rules of `vbaFormula` and the DLL rules of `vbaExport`.
  let info = mapSignature(procDef)
  register(procDef, info, "{.vbaMap.}")
  result =
    newStmtList(procDef, checksGuard(procDef, "{.vbaMap.}"), mapStub(procDef, info))
