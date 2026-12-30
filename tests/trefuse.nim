## Compile-time refusals of `{.vbaExport.}`: `nim check` on one fixture per case.
## Each refused case fails at the proc's line, names the parameter (or "result") and its type,
## and lists every supported type. Aliases and distinct types of a supported type are accepted.
## Saw fail first: with the name-matching macro, uint32 compiled and the alias was refused.
## Removing the refusal in the macro (src/nimvba/exports.nim) makes every refused fixture
## compile; matching the written type name instead of the resolved one refuses `aliases.nim`.
## Removing the duplicate-name check lets `duplicate.nim` compile.
## Saw fail first: before the macro emitted its `when` beside the stub, `objOff.nim`
## compiled: only the global overflow, bound and range switches were seen. Not emitting
## the `when` lets `danger.nim` compile; emitting it outside a DLL refuses `dangerExe.nim`;
## taking one name out of the six lets that check's fixture compile (`boundOff.nim`,
## `rangeOff.nim`, `objOff.nim`, `fieldOff.nim`, `assertionsOff.nim`), and without
## `overflowChecks` the message of `danger.nim` names another check. Dropping the
## `nimPanics` test lets `panics.nim` and `nimPanics.nim` compile, dropping the quirky
## test lets `quirky.nim` compile.
## A seq or Cell result omitted "not supported yet"; before such results were written, the
## result procs of `forms.nim` were refused. Before write-back, `var` on any parameter was
## "not supported yet"; accepting it on a scalar compiles `varInt.nim`. Before defaults, every
## default was "not supported yet"; dropping the literal check compiles `defaultConst.nim`,
## dropping the order check compiles `defaultOrder.nim`. Accepting any one-parameter proc for
## `{.vbaMap.}` compiles `mapInt.nim`. Before lists, tables and cells were read,
## `forms.nim` was refused; reading the element of a `seq` without following a `distinct`
## refuses its `seq[Id]`, and recognising `Cell` by `ntyObject` refuses its alias `Value`.
## `typedesc` and `static[int]` were refused as a generic proc, without the supported list.
## Saw fail first: while the macro skipped the whole of `writeVbaFiles` for an empty output
## name, `keywordName.nim` and `cellName.nim` compiled.
## Saw fail first: `{.vbaFormula.}` took a `var` parameter and a proc with no result; each
## of its two guards removed compiles its fixtures (`formulaVar`, `formulaVarCell`,
## `formulaSub`).
## Saw fail first: `sum`, `XLookup` and `Max` compiled as formula or map before the list.
## Without `toLowerAscii` in `isExcelFunction` the block `excel_names` and `formulaExcelCase`
## fail; each `refuseCellName` call removed compiles its fixtures; refusing under
## `vbaExport` too refuses `exportExcelName`.
## Saw fail first: with the `r`, `c`, `rc` test of `refuseCellName` removed, `formulaRef0.nim`
## compiled; with those names refused by `vbanames.isCellReference`, which every export
## and parameter name passes through, `exportRefNames0.nim` was refused.
## Saw fail first: with the `isRefusedMacroName` test removed from `refuseCellName`,
## `formulaStep0.nim` and `formulaMacro0.nim` compiled; with `run` dropped from the list
## `formulaMacro0.nim` did and the count of 103 failed; with `start` added to it
## `formulaStart.nim` was refused and the count of 103 failed; with `hline` replaced by
## `histogram` the comparison with xlmnames.txt failed.
## Refusing the name under `vbaExport` too refuses `exportStep.nim`, and refusing a
## parameter of that name refuses `paramStep.nim`.
## Saw fail first: with `local` not in `vbanames.Keywords`, `localName.nim` and
## `localParam.nim` compiled.
## Saw fail first: without `lineinput` in the list `lineInputName.nim` compiled, and without
## the `vb_` rule the three `attribute*.nim` fixtures did.
## Saw fail first: without `application` in `vbanames.WrapperNames` both `application*.nim`
## compiled, and with `typename` only in `ModuleNames` `typeNameParam.nim` did.
## Saw fail first: with a checks guard on the built-in exports (src/nimvba/builtins.nim),
## the checks-off fixture `mapChecks.nim` got that module's error first. `nim check` goes
## on after an error, so the fixture's own line was in the output too and the case passed;
## a build stops at the first. Every compiler `Error:` line is at the proc now.
## Saw fail first: stacked pragmas blamed the declaration kind, and generic procs
## and duplicate names were refused without saying how to export them.
## Saw fail first: checking the Double before it narrowed let `defaultSingleInf.nim`
## compile with `As Single = inf`. With Nim 2.2.0 it still compiled while the check
## converted to `float32`, which that version does not narrow at compile time.

import std/[os, osproc, strutils]
include nimvba/excelnames

block excel_names:
  doAssert excelFunctionNames.len == 453, $excelFunctionNames.len
  doAssert excelFunctionNames.isSorted
  for name in ["sum", "log", "left", "max", "xlookup"]:
    doAssert name in excelFunctionNames and isExcelFunction(name.toUpperAscii), name
  doAssert not isExcelFunction("addInts")

const
  types = "int16, int32, int64, int, uint8, float32, float64, float, bool, string"
  supported = types & ", Cell, and seq[T] and seq[seq[T]] of those"
  head = "import nimvba/exports\n\n"
  okProc = "proc ok(a: int32): int32 {.vbaExport.} = a\n"
  onePragma =
    "a proc takes one of vbaExport, vbaFormula and vbaMap. " &
    "vbaFormula already serves VBA code too."
  concreteProc =
    "a generic proc cannot be exported. Export one proc for each concrete type."
  renameOverload = "VBA has no overloads. Rename one of the procs."

type Case = object
  name, source, needle, flags: string
  top: string ## text above the import, "" for none
  line: int

proc refused(name, param, typ: string, line = 3, source = ""): Case =
  ## A fixture whose parameter (or result, for `param == ""`) has an unsupported type.
  let what =
    if param.len == 0:
      "result"
    else:
      "parameter '" & param & "'"
  let src =
    if source.len > 0:
      source
    elif param.len == 0:
      "proc bad(): " & typ & " {.vbaExport.} = discard\n"
    else:
      "proc bad(" & param & ": " & typ & ") {.vbaExport.} = discard\n"
  Case(
    name: name,
    source: src,
    line: line,
    needle:
      "{.vbaExport.} bad: " & what & " has type " & typ & "; supported: " & supported,
  )

proc noDefault(name, param, decl: string, line = 3, top = ""): Case =
  ## A fixture whose list, table or Cell parameter has a default.
  Case(
    name: name,
    line: line,
    source: top & "proc bad(" & param & ": " & decl & ") {.vbaExport.} = discard\n",
    needle:
      "{.vbaExport.} bad: parameter '" & param & "' has a default value: a default " &
      "is supported only on a number, bool or string parameter",
  )

proc badDefault(name, param, decl, shown, why: string, line = 3, top = ""): Case =
  ## A fixture whose scalar or text parameter has a default VBA cannot write as a literal.
  Case(
    name: name,
    line: line,
    source: top & "proc bad(" & param & ": " & decl & ") {.vbaExport.} = discard\n",
    needle:
      "{.vbaExport.} bad: parameter '" & param & "' has the default " & shown & ": " &
      why,
  )

proc mapCase(name, signature, why: string, sep = ": ", top = ""): Case =
  ## A `{.vbaMap.}` fixture with a signature other than the two accepted ones.
  Case(
    name: name,
    line: 4 + top.count('\n'),
    source:
      "import nimvba/cell\n" & top & "proc bad" & signature & " {.vbaMap.} = discard\n",
    needle:
      "{.vbaMap.} bad" & sep & why & "; a per-cell proc takes and returns one Cell " &
      "or one float64: proc f(c: Cell): Cell or proc f(x: float64): float64",
  )

proc varScalar(name, param, typ: string, line = 3, source = ""): Case =
  ## A fixture with `var` on a scalar or text parameter.
  let src =
    if source.len > 0:
      source
    else:
      "proc bad(" & param & ": " & typ & ") {.vbaExport.} = discard\n"
  Case(
    name: name,
    source: src,
    line: line,
    needle:
      "{.vbaExport.} bad: parameter '" & param & "' has type " & typ &
      ": var is supported on a seq[T], seq[seq[T]] or Cell parameter, whose new value " &
      "replaces the caller's Variant",
  )

proc formula(name, signature, why: string, line = 3, top = ""): Case =
  ## A `{.vbaFormula.}` fixture the pragma refuses.
  Case(
    name: name,
    line: line,
    source: top & "proc bad" & signature & " {.vbaFormula.} = discard\n",
    needle: "{.vbaFormula.} bad: " & why,
  )

proc checkOff(name, check, flags: string, line = 3, source = okProc, top = ""): Case =
  ## A DLL fixture whose exported proc `ok` is compiled with `check` off.
  Case(
    name: name,
    source: source,
    top: top,
    line: line,
    flags: "--app:lib " & flags,
    needle: "{.vbaExport.} ok: " & check & " is off at this proc",
  )

proc endsProcess(name, flag: string): Case =
  ## A DLL fixture built with a switch that keeps a Defect from reaching the stub.
  Case(
    name: name,
    source: okProc,
    line: 3,
    flags: "--app:lib " & flag,
    needle:
      "{.vbaExport.} ok: --panics:on, -d:nimPanics or --exceptions:quirky makes a " &
      "Defect end the process (Excel)",
  )

proc nimCheck(nim, cache, path: string, flags = ""): (string, int) =
  execCmdEx(
    nim & " check --hints:off --warnings:off " & flags & " --nimcache:" &
      quoteShell(cache) & " " & quoteShell(path)
  )

proc expectRefused(nim, cache, dir: string, c: Case) =
  let path = dir / c.name & ".nim"
  writeFile(path, c.top & head & c.source)
  let (output, code) = nimCheck(nim, cache / c.name, path, c.flags)
  doAssert code != 0, c.name & ".nim compiled:\n" & output
  doAssert c.needle in output, c.name & ".nim missing '" & c.needle & "':\n" & output
  let at = c.name & ".nim(" & $c.line & ", "
  doAssert at in output, c.name & ".nim error not on line " & $c.line & ":\n" & output
  for line in output.splitLines:
    doAssert ") Error:" notin line or at in line,
      c.name & ".nim: an error elsewhere:\n" & line

proc expectAccepted(nim, cache, dir, name, source: string, flags = "") =
  let path = dir / name & ".nim"
  writeFile(path, head & source)
  let (output, code) = nimCheck(nim, cache / name, path, flags)
  doAssert code == 0, name & ".nim refused:\n" & output

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  let dir = getTempDir() / "nimvba-trefuse-" & $getCurrentProcessId()
  createDir(dir)
  let cache = dir / "cache"
  let nim =
    quoteShell(getCurrentCompilerExe()) & " --path:" & quoteShell(root / "src") &
    " --path:" & quoteShell(root / "deps" / "winim")

  let cases = @[
    refused("uint32", "a", "uint32"),
    refused("uint", "a", "uint"),
    refused("int8", "a", "int8"),
    refused("char", "c", "char"),
    refused("cstring", "s", "cstring"),
    refused("pointer", "p", "pointer"),
    refused("ptrT", "p", "ptr int32"),
    refused("wide", "w", "WideCString"),
    refused("range", "n", "Natural"),
    refused(
      "object", "p", "Point", 6,
      "type Point = object\n  x: int32\n\nproc bad(p: Point) {.vbaExport.} =\n  discard\n",
    ),
    refused("tuple", "t", "(int32, int32)"),
    refused(
      "enum", "d", "Dir", 5,
      "type Dir = enum\n  north, south\nproc bad(d: Dir) {.vbaExport.} = discard\n",
    ),
    refused("array", "a", "array[4, int32]"),
    refused("openArray", "a", "openArray[int32]"),
    refused("sink", "s", "sink string"),
    refused(
      "distinctBad", "a", "Id", 4,
      "type Id = distinct uint32\nproc bad(a: Id) {.vbaExport.} = discard\n",
    ),
    refused("result", "", "uint32"),
    refused(
      "resultObject", "", "Point", 5,
      "type Point = object\n  x: int32\nproc bad(): Point {.vbaExport.} = discard\n",
    ),
    refused(
      "secondParam", "b", "char", 3,
      "proc bad(a: int32; b: char) {.vbaExport.} = discard\n",
    ),
    refused("seqElement", "a", "seq[uint32]"),
    refused("tableElement", "a", "seq[seq[char]]"),
    refused("threeLevels", "a", "seq[seq[seq[float64]]]"),
    refused(
      "seqObject", "a", "seq[Point]", 5,
      "type Point = object\n  x: int32\nproc bad(a: seq[Point]) {.vbaExport.} = discard\n",
    ),
    varScalar("varInt", "a", "var int32"),
    varScalar("varText", "s", "var string"),
    varScalar(
      "varAlias", "n", "var Num", 4,
      "type Num = float64\nproc bad(n: var Num) {.vbaExport.} = discard\n",
    ),
    refused("listResult", "", "seq[uint32]"),
    refused(
      "threeLevelResult", "", "seq[seq[seq[Cell]]]", 4,
      "import nimvba/cell\nproc bad(): seq[seq[seq[Cell]]] {.vbaExport.} = discard\n",
    ),
    refused("typedesc", "a", "typedesc"),
    refused("staticInt", "a", "static[int]"),
    noDefault("defaultList", "a", "seq[float64] = @[1.0]"),
    noDefault("defaultTable", "a", "seq[seq[Cell]] = @[]", 4, "import nimvba/cell\n"),
    noDefault("defaultCell", "c", "Cell = emptyCell()", 4, "import nimvba/cell\n"),
    badDefault(
      "defaultConst", "f", "float64 = K", "K",
      "a default must be a literal: a number, true, false or a string", 4,
      "const K = 2.0\n",
    ),
    badDefault(
      "defaultCall", "f", "float64 = k()", "k()",
      "a default must be a literal: a number, true, false or a string", 4,
      "proc k(): float64 = 2.0\n",
    ),
    badDefault(
      "defaultBig", "n", "int64 = 9007199254740993", "9007199254740993'i64",
      "VBA has no exact literal for a whole number beyond 2^53",
    ),
    badDefault(
      "defaultNan", "x", "float64 = NaN", "NaN",
      "a default must be a literal: a number, true, false or a string",
    ),
    badDefault(
      "defaultInf", "x", "float64 = 1e400", "inf",
      "VBA has no literal for a number that is not finite",
    ),
    badDefault(
      "defaultSingleInf", "x", "float32 = 1e300", "1e+300",
      "VBA has no literal for a number that is not finite",
    ),
    badDefault(
      "defaultSingleLimit", "x", "float32 = 3.4028236e38", "3.4028236e+38",
      "VBA has no literal for a number that is not finite",
    ),
    badDefault(
      "defaultSingleNegInf", "x", "float32 = -1e300", "-1e+300",
      "VBA has no literal for a number that is not finite",
    ),
    badDefault(
      "defaultUnicode", "s", "string = \"J\xc3\xb6rg\"", "\"J\xc3\xb6rg\"",
      "a text default must be printable ASCII, as the VBA module is",
    ),
    Case(
      name: "defaultOrder",
      line: 3,
      source: "proc bad(a = 1'i32; b: int32) {.vbaExport.} = discard\n",
      needle:
        "{.vbaExport.} bad: parameter 'b' has no default value but follows 'a', " &
        "which has one; VBA's Optional parameters come last",
    ),
    Case(
      name: "generic",
      line: 3,
      source: "proc bad[T](a: T) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} bad: " & concreteProc,
    ),
    Case(
      name: "genericFormula",
      line: 3,
      source: "proc bad[T](a: T): T {.vbaFormula.} = a\n",
      needle: "{.vbaFormula.} bad: " & concreteProc,
    ),
    Case(
      name: "genericMap",
      line: 3,
      source: "proc bad[T](a: T): T {.vbaMap.} = a\n",
      needle: "{.vbaMap.} bad: " & concreteProc,
    ),
    Case(
      name: "duplicate",
      line: 4,
      source:
        "proc addInts(a: int32) {.vbaExport.} = discard\n" &
        "proc AddInts(a: int64) {.vbaExport.} = discard\n",
      needle:
        "{.vbaExport.} AddInts: another export is already named addInts (VBA names ignore case). " &
        renameOverload,
    ),
    formula(
      "formulaVar",
      "(a: var seq[float64]): float64",
      "parameter 'a' is var, but a " & "formula cannot change its arguments",
    ),
    formula(
      "formulaVarCell",
      "(c: var Cell): float64",
      "parameter 'c' is var, but a " & "formula cannot change its arguments",
      4,
      "import nimvba/cell\n",
    ),
    formula(
      "formulaSub",
      "(a: int32)",
      "the proc has no result, but a formula must return " & "a value",
    ),
    formula(
      "formulaType",
      "(a: uint32): int32",
      "parameter 'a' has type uint32; supported: " & supported,
    ),
    Case(
      name: "formulaKeyword",
      line: 3,
      flags: "--app:lib",
      source: "proc `end`(a: int32): int32 {.vbaFormula.} = a\n",
      needle: "{.vbaFormula.} 'end' is a VBA keyword; rename the proc",
    ),
    Case(
      name: "formulaPanics",
      line: 3,
      flags: "--app:lib --panics:on",
      source: "proc ok(a: int32): int32 {.vbaFormula.} = a\n",
      needle: "{.vbaFormula.} ok: --panics:on, -d:nimPanics or --exceptions:quirky",
    ),
    Case(
      name: "formulaChecks",
      line: 3,
      flags: "--app:lib --overflowChecks:off",
      source: "proc ok(a: int32): int32 {.vbaFormula.} = a\n",
      needle: "{.vbaFormula.} ok: overflowChecks is off at this proc",
    ),
    Case(
      name: "formulaExcelName",
      line: 3,
      source: "proc sum(a: int32): int32 {.vbaFormula.} = a\n",
      needle:
        "{.vbaFormula.} sum: in a cell Excel would use its own function of that name",
    ),
    Case(
      name: "formulaExcelCase",
      line: 3,
      source: "proc XLookup(a: int32): int32 {.vbaFormula.} = a\n",
      needle: "{.vbaFormula.} XLookup: in a cell Excel would use its own function",
    ),
    Case(
      name: "mapExcelName",
      line: 3,
      source: "proc Max(x: float64): float64 {.vbaMap.} = x\n",
      needle: "{.vbaMap.} Max: in a cell Excel would use its own function of that name",
    ),
    mapCase("mapTwo", "(a, b: float64): float64", "takes 2 parameters"),
    mapCase("mapNone", "(): Cell", "takes 0 parameters"),
    mapCase(
      "mapVar",
      "(c: var Cell): Cell",
      "parameter 'c' is var, but a per-cell proc " & "returns its new cell",
    ),
    mapCase(
      "mapInt", "(x: int32): int32", "(x: int32): int32 cannot be a per-cell proc", ""
    ),
    mapCase(
      "mapMixed", "(c: Cell): float64", "(c: Cell): float64 cannot be a per-cell proc",
      "",
    ),
    mapCase("mapNoResult", "(x: float64)", "(x: float64) cannot be a per-cell proc", ""),
    mapCase(
      "mapList", "(x: seq[float64]): seq[float64]",
      "(x: seq[float64]): seq[float64] cannot be a per-cell proc", "",
    ),
    mapCase(
      "mapDistinct",
      "(x: Amount): Amount",
      "(x: Amount): Amount cannot be a per-cell " & "proc",
      "",
      "type Amount = distinct float64\n",
    ),
    mapCase("mapDefault", "(x = 1.0): float64", "parameter 'x' has a default value"),
    Case(
      name: "mapChecks",
      line: 3,
      flags: "--app:lib --overflowChecks:off",
      source: "proc ok(x: float64): float64 {.vbaMap.} = x\n",
      needle: "{.vbaMap.} ok: overflowChecks is off at this proc",
    ),
    Case(
      name: "mapPanics",
      line: 3,
      flags: "--app:lib --panics:on",
      source: "proc ok(x: float64): float64 {.vbaMap.} = x\n",
      needle: "{.vbaMap.} ok: --panics:on, -d:nimPanics or --exceptions:quirky",
    ),
    Case(
      name: "mapDuplicate",
      line: 4,
      source:
        "proc twice(x: float64): float64 {.vbaExport.} = x\n" &
        "proc Twice(x: float64): float64 {.vbaMap.} = x\n",
      needle:
        "{.vbaMap.} Twice: another export is already named twice (VBA names ignore case). " &
        renameOverload,
    ),
    Case(
      name: "exportAndFormula",
      line: 3,
      source: "proc bad(x: float64): float64 {.vbaExport, vbaFormula.} = x\n",
      needle: onePragma,
    ),
    Case(
      name: "formulaAndMap",
      line: 3,
      source: "func bad(x: float64): float64 {.vbaFormula, vbaMap.} = x\n",
      needle: onePragma,
    ),
    Case(
      name: "mapAndExport",
      line: 3,
      source: "proc bad(x: float64): float64 {.vbaMap, vbaExport.} = x\n",
      needle: onePragma,
    ),
    Case(
      name: "ordinaryMacro",
      line: 6,
      source:
        "import std/macros\n" & "macro passthrough(p: typed): untyped =\n" &
        "  newStmtList(p, newEmptyNode(), newEmptyNode())\n" &
        "proc bad(x: float64): float64 {.vbaExport, passthrough.} = x\n",
      needle: "{.vbaExport.} applies to a proc or a func",
    ),
    Case(
      name: "nonProcExpansion",
      line: 6,
      source:
        "import std/macros\n" & "macro replaceProc(p: typed): untyped =\n" &
        "  newStmtList(newTree(nnkDiscardStmt, newEmptyNode()), newEmptyNode(), newEmptyNode())\n" &
        "proc bad(x: float64): float64 {.vbaExport, replaceProc.} = x\n",
      needle: "{.vbaExport.} applies to a proc or a func",
    ),
    # The VBA name rules need no DLL name: a check without -o applies them too.
    Case(
      name: "keywordName",
      line: 3,
      flags: "--app:lib",
      source: "proc `end`(a: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} 'end' is a VBA keyword; rename the proc",
    ),
    # `Local` is reserved by the VBA editor; the language specification does not list it.
    Case(
      name: "localName",
      line: 3,
      flags: "--app:lib",
      source: "proc LoCal(a: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} 'LoCal' is a VBA keyword; rename the proc",
    ),
    Case(
      name: "localParam",
      line: 3,
      flags: "--app:lib",
      source: "proc total(LOCAL: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} parameter 'LOCAL' is a VBA keyword; rename it",
    ),
    Case(
      name: "lineInputName",
      line: 3,
      flags: "--app:lib",
      source: "proc LineInput(a: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} 'LineInput' is a VBA keyword; rename the proc",
    ),
    Case(
      name: "attributeName",
      line: 3,
      flags: "--app:lib",
      source: "proc VB_Name(a: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} 'VB_Name' is a VBA keyword; rename the proc",
    ),
    Case(
      name: "attributeParam",
      line: 3,
      flags: "--app:lib",
      source: "proc total(vb_Other: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} parameter 'vb_Other' is a VBA keyword; rename it",
    ),
    Case(
      name: "attributeMap",
      line: 4,
      flags: "--app:lib",
      source: "import nimvba/cell\nproc VB_Twice(x: float64): float64 {.vbaMap.} = x\n",
      needle: "'VB_Twice' is a VBA keyword; rename the proc",
    ),
    # Names every function of the generated module may use.
    Case(
      name: "applicationName",
      line: 3,
      flags: "--app:lib",
      source: "proc Application(a: int32) {.vbaExport.} = discard\n",
      needle:
        "'Application' is the name of a procedure or value the generated module uses",
    ),
    Case(
      name: "applicationParam",
      line: 3,
      flags: "--app:lib",
      source: "proc total(application: int32) {.vbaExport.} = discard\n",
      needle:
        "parameter 'application' is the name of a procedure or value the " &
        "generated module uses",
    ),
    Case(
      name: "typeNameName",
      line: 3,
      flags: "--app:lib",
      source: "proc TypeName(a: int32) {.vbaExport.} = discard\n",
      needle: "'TypeName' is the name of a procedure or value the generated module uses",
    ),
    Case(
      name: "typeNameParam",
      line: 3,
      flags: "--app:lib",
      source: "proc total(typeName: int32) {.vbaExport.} = discard\n",
      needle:
        "parameter 'typeName' is the name of a procedure or value the " &
        "generated module uses",
    ),
    Case(
      name: "cellName",
      line: 3,
      flags: "--app:lib",
      source: "proc total(b2: int32) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} parameter 'b2' is a cell reference in Excel; rename it",
    ),
    # A Defect that could not reach the stub: one message for the three switches.
    endsProcess("panics", "--panics:on"),
    endsProcess("nimPanics", "-d:nimPanics"),
    endsProcess("quirky", "--exceptions:quirky"),
    # One of the six checks off at the exported proc: the message names the first found.
    checkOff("danger", "overflowChecks", "-d:danger"),
    checkOff("checksOff", "overflowChecks", "--checks:off"),
    checkOff("releaseChecks", "overflowChecks", "-d:release --checks:off"),
    checkOff("overflowOff", "overflowChecks", "--overflowChecks:off"),
    checkOff("boundOff", "boundChecks", "--boundChecks:off"),
    checkOff("rangeOff", "rangeChecks", "--rangeChecks:off"),
    checkOff("objOff", "objChecks", "--objChecks:off"),
    checkOff("fieldOff", "fieldChecks", "--fieldChecks:off"),
    checkOff("assertionsOff", "assertions", "--assertions:off"),
    # However the check was turned off: a push above the proc, a push at the top of the
    # module, the bare pragma statement.
    checkOff("pushChecks", "overflowChecks", "", 4, "{.push checks: off.}\n" & okProc),
    checkOff(
      "pushTop",
      "overflowChecks",
      "",
      6,
      "proc helper(a: int32): int32 = a\n\n" & okProc,
      "{.push checks: off.}\n",
    ),
    checkOff(
      "pushBound",
      "boundChecks",
      "-d:release",
      4,
      "{.push boundChecks: off.}\n" & okProc,
    ),
    checkOff(
      "bareOverflow", "overflowChecks", "", 4, "{.overflowChecks: off.}\n" & okProc
    ),
    # The error is at the proc's line, not at the pragma's.
    checkOff(
      "wrapped", "overflowChecks", "", 4,
      "{.push checks: off.}\nproc ok(\n    a: int32): int32 {.vbaExport.} = a\n",
    ),
  ]
  for c in cases:
    expectRefused(nim, cache, dir, c)

  # `=r(1)`, `=c(1)` and `=rc(1)` in a cell are references to Excel and show `#REF!`.
  for i, cellName in ["r", "R", "c", "C", "rc", "RC", "Rc"]:
    let why = " '" & cellName & "' is a cell reference in Excel; rename the proc"
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "formulaRef" & $i,
        line: 3,
        source: "proc " & cellName & "(a: int32): int32 {.vbaFormula.} = a\n",
        needle: "{.vbaFormula.}" & why,
      ),
    )
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "mapRef" & $i,
        line: 3,
        source: "proc " & cellName & "(x: float64): float64 {.vbaMap.} = x\n",
        needle: "{.vbaMap.}" & why,
      ),
    )

  # A proc a cell cannot call and a parameter of any export may carry them. Nim reads `Rc`
  # and `RC` as one name and VBA reads `r` and `R` as one, hence three fixtures.
  for i, names in [["r", "c", "rc"], ["R", "C", "RC"], ["Rc", "r", "c"]]:
    var source = ""
    for n in names:
      source.add "proc " & n & "(a: int32): int32 {.vbaExport.} = a\n"
    expectAccepted(nim, cache, dir, "exportRefNames" & $i, source, "--app:lib")
    let params = names.join(", ") & ": float64"
    source =
      "proc total(" & params & ") {.vbaExport.} = discard\n" & "proc totals(" & params &
      "): float64 {.vbaFormula.} = 0.0\n"
    for j, n in names:
      source.add "proc each" & $j & "(" & n & ": float64): float64 {.vbaMap.} = " & n &
        "\n"
    expectAccepted(nim, cache, dir, "refParams" & $i, source, "--app:lib")

  # Excel refuses `=step(2)` in a cell; from VBA the same function works.
  for i, stepName in ["step", "Step", "STEP"]:
    let why =
      " '" & stepName & "': Excel refuses this name in a cell formula; rename the proc"
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "formulaStep" & $i,
        line: 3,
        source: "proc " & stepName & "(a: int32): int32 {.vbaFormula.} = a\n",
        needle: "{.vbaFormula.}" & why,
      ),
    )
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "mapStep" & $i,
        line: 3,
        source: "proc " & stepName & "(x: float64): float64 {.vbaMap.} = x\n",
        needle: "{.vbaMap.}" & why,
      ),
    )
  expectAccepted(
    nim, cache, dir, "exportStep", "proc step(a: int32): int32 {.vbaExport.} = a\n",
    "--app:lib",
  )
  expectAccepted(
    nim, cache, dir, "paramStep",
    "proc total(step: int32): int32 {.vbaFormula.} = step\n", "--app:lib",
  )

  # The rest of the list: three more names, mixed case, under both pragmas.
  for i, macroName in ["Run", "ERROR", "zoom"]:
    let why =
      " '" & macroName & "': Excel refuses this name in a cell formula; rename the proc"
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "formulaMacro" & $i,
        line: 3,
        source: "proc " & macroName & "(a: int32): int32 {.vbaFormula.} = a\n",
        needle: "{.vbaFormula.}" & why,
      ),
    )
    expectRefused(
      nim,
      cache,
      dir,
      Case(
        name: "mapMacro" & $i,
        line: 3,
        source: "proc " & macroName & "(x: float64): float64 {.vbaMap.} = x\n",
        needle: "{.vbaMap.}" & why,
      ),
    )
  expectAccepted(
    nim, cache, dir, "exportMacro",
    "proc Run(a: int32): int32 {.vbaExport.} = a\nproc zoom(a: int32): int32 {.vbaExport.} = a\n",
    "--app:lib",
  )
  expectAccepted(
    nim, cache, dir, "paramMacro",
    "proc total(error: int32, zoom: int32): int32 {.vbaFormula.} = error + zoom\n",
    "--app:lib",
  )
  # The list is exactly the names of xlmnames.txt minus the 20 that Excel leaves free
  # (they show #NAME? and stay usable), in order, none twice.
  const free = [
    "anova1", "anova2", "anova3", "descr", "embed", "expon", "fourier", "ftestv",
    "histogram", "mcorrel", "mcovar", "moveavg", "pttestm", "pttestv", "random",
    "rankperc", "regress", "start", "ttestm", "ztestm",
  ]
  var expected: seq[string] = @[]
  for line in readFile(
    currentSourcePath().parentDir.parentDir / "examples/acceptance/xlmnames.txt"
  ).splitLines:
    let name = line.strip
    if name.len > 0 and name notin free:
      expected.add name
  doAssert expected.len == 103, $expected.len
  doAssert @refusedMacroNames == expected.sorted, "the list differs from xlmnames.txt"
  for i, name in refusedMacroNames:
    doAssert i == 0 or refusedMacroNames[i - 1] < name, name & " is out of order"
    doAssert isRefusedMacroName(name.toUpperAscii), name
  # Excel leaves `start` free.
  expectAccepted(
    nim, cache, dir, "formulaStart", "proc start(a: int32): int32 {.vbaFormula.} = a\n",
    "--app:lib",
  )

  # Names that only begin like one are accepted under every pragma.
  var near = ""
  for n in ["rb", "cr", "rcx"]:
    near.add "proc " & n & "(a: int32): int32 {.vbaFormula.} = a\n" & "proc " & n &
      "Map(" & n & ": float64): float64 {.vbaMap.} = " & n & "\n" & "proc " & n & "Out(" &
      n & ": int32) {.vbaExport.} = discard\n"
  expectAccepted(nim, cache, dir, "nearRefNames", near, "--app:lib")

  # Only a function a cell may use is refused Excel's names.
  expectAccepted(
    nim, cache, dir, "exportExcelName",
    "proc sum(a: int32): int32 {.vbaExport.} = a\nproc Max(a: int32) {.vbaExport.} = discard\n",
    "--app:lib",
  )

  # Outside a DLL there is no stub whose catch the switches would take away.
  expectAccepted(nim, cache, dir, "dangerExe", okProc, "-d:danger")
  # -d:release and a debug build keep the six checks. What is off only inside the proc's
  # body, or was popped before the proc, is not off at the proc.
  expectAccepted(nim, cache, dir, "releaseLib", okProc, "--app:lib -d:release")
  expectAccepted(nim, cache, dir, "debugLib", okProc, "--app:lib")
  expectAccepted(
    nim,
    cache,
    dir,
    "pushInBody",
    "proc ok(a: int32): int32 {.vbaExport.} =\n" &
      "  {.push checks: off.}\n  result = a + 1\n  {.pop.}\n",
    "--app:lib",
  )
  expectAccepted(
    nim,
    cache,
    dir,
    "poppedPush",
    "{.push checks: off.}\n" & "proc helper(a: int32): int32 = a + 1\n{.pop.}\n" & okProc,
    "--app:lib",
  )

  # Every name of the message is accepted, as parameter and as result, and so is no result.
  var all = "proc everything("
  var i = 0
  for t in types.split(", "):
    if i > 0:
      all.add "; "
    all.add "p" & $i & ": " & t
    inc i
  all.add ") {.vbaExport.} = discard\n"
  for t in types.split(", "):
    all.add "proc give_" & t & "(): " & t & " {.vbaExport.} = default(" & t & ")\n"
  all.add "func pure(x: int32): int32 {.vbaExport.} =\n  x\n"
  expectAccepted(nim, cache, dir, "supported", all)

  # A list, a table and a Cell of every supported type, aliases and distinct types included.
  var forms =
    "import nimvba/cell\ntype\n  Id = distinct int64\n  Row = seq[float64]\n" &
    "  Value = Cell\n  Num = int32\nproc lists("
  i = 0
  for t in types.split(", ") & @["Cell", "Id", "Value"]:
    if i > 0:
      forms.add "; "
    forms.add "list" & $i & ": seq[" & t & "]; table" & $i & ": seq[seq[" & t & "]]"
    inc i
  forms.add "; c: Cell; v: Value; r: seq[Row]) {.vbaExport.} = discard\n"
  i = 0
  for t in types.split(", ") & @["Cell", "Id", "Value"]:
    forms.add "proc list" & $i & "(): seq[" & t & "] {.vbaExport.} = discard\n"
    forms.add "proc table" & $i & "(): seq[seq[" & t & "]] {.vbaExport.} = discard\n"
    inc i
  forms.add "proc one(): Cell {.vbaExport.} = discard\n"
  forms.add "proc defaults(a = 2.0; b = \"x\"; c = true; d: int16 = -3; e: float32 = 1.5; " &
    "f: uint8 = 7; g = 5'i64; h: Num = 4) {.vbaExport.} = discard\n"
  forms.add "proc m1(c: Cell): Cell {.vbaMap.} = c\nfunc m2(x: float): float {.vbaMap.} = x\n" &
    "proc m3(v: Value): Value {.vbaMap.} = v\nproc m4(x: float64): float64 {.vbaMap.} =\n" &
    "  ## Doubles.\n  x * 2\n"
  forms.add "proc back(a: var seq[int16]; b: var seq[seq[Cell]]; c: var Cell; d: var Value; " &
    "e: var seq[Id]; f: var seq[Row]) {.vbaExport.} = discard\n"
  expectAccepted(nim, cache, dir, "forms", forms)

  # An alias or a distinct type of a supported type resolves to its base.
  expectAccepted(
    nim, cache, dir, "aliases",
    """
type
  Num = int32
  Id = distinct int64
  Name = distinct string
  Flag = distinct bool
  Twice = distinct Num

proc aliases(a: Num; b: Id; c: Name; d: Flag; e: Twice; f: byte; g: cint): Num {.vbaExport.} =
  a

proc named(): Name {.vbaExport.} =
  Name("x")
""",
  )
  removeDir(dir)

main()
