## texports.nim — verify the vbaExport macro and its compile-time list.
## Saw fail first: with the temp-file channel, `vbaExports` did not exist, a compile saw the
## declarations of an earlier compile in the same temporary directory (`separateCompiles`),
## and a Windows-target check without TEMP failed to open `/tmp\nimvba_decls.tmp`
## (`crossCheckWritesNothing`). Hashing only the name keeps the symbol when a type changes.
## Making `vbaExports` an argument-less compile-time proc folds it to the list as it was where
## `listedLater` is defined (1 entry). Filling every export's `form` as a function, or every
## `shape` as a scalar, fails the static assertions on them.
## Hashing name and ExportType only (`signature` without shape, write-back, default, result
## shape or form) keeps one symbol for a scalar and a list, for `var` and by-value, for two
## defaults, and for a function and a map (`symbol_covers_every_part_of_the_signature`).
## Recording every real parameter as a scalar gives `f(x: float64)` and `f(x: seq[float64])`
## one symbol (`symbol_covers_every_form_of_a_real_proc`).

import std/[macros, os, osproc, strutils]
import nimvba/[hosts, types]
import nimvba/registry
import nimvba/exports
import sharedexport

macro listedLater(): untyped =
  # Defined before the exports below: the list must be read when the macro runs.
  newLit(vbaExports().len)

# ---------------------------------------------------------------------------
# Compile-time check: these procs must compile with correct pragmas.
# If the macro is broken this file won't compile.
# ---------------------------------------------------------------------------

proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  ## Adds two whole numbers.
  a + b

type Num = int32

proc nimNum*(a: Num): Num {.vbaExport.} =
  a

proc nimScale*(v: float64, f: float64): float64 {.vbaExport.} =
  v * f

proc nimGreeting*(name: string): void {.vbaExport.} =
  discard name

# func keyword must also be accepted by the macro
func nimSquare*(x: int32): int32 {.vbaExport.} =
  x * x

# ---------------------------------------------------------------------------
# Compile-time assertions on the registry
# ---------------------------------------------------------------------------

static:
  doAssert listedLater() == 6, "a macro defined earlier reads the whole list"
  let list = vbaExports()
  var names: seq[string]
  for e in list:
    names.add e.name
  doAssert names ==
    @["nimTwice", "nimAdd", "nimNum", "nimScale", "nimGreeting", "nimSquare"], $names
  let add = list[1]
  doAssert add.doc == "Adds two whole numbers.", add.doc
  doAssert add.symbol == symbolFor(add) and add.symbol.startsWith("nimAdd_")
  doAssert add.symbol.len == "nimAdd_".len + 8
  doAssert add.params.len == 2 and add.params[1].name == "b"
  doAssert add.params[0].nimType == "int32" and add.params[0].kind == etInt32
  doAssert vbaType(add.params[0].kind) == "Long"
  doAssert add.hasResult and add.resultKind == etInt32 and add.resultNimType == "int32"
  doAssert list[0].doc == "Doubles a number.", "an export from another module"
  let num = list[2]
  doAssert num.doc == ""
  doAssert num.params[0].nimType == "Num" and num.params[0].kind == etInt32
  doAssert num.resultNimType == "Num" and num.resultKind == etInt32
  let greeting = list[4]
  doAssert not greeting.hasResult and greeting.params[0].kind == etString
  doAssert add.form == efFunction and greeting.form == efSub
  doAssert add.params[0].shape == vsScalar and add.resultShape == vsScalar
  doAssert greeting.params[0].shape == vsText
  doAssert not add.params[0].writeBack and add.params[0].default == ""
  doAssert vbaType(greeting.params[0].kind) == "String"

# ---------------------------------------------------------------------------
# Runtime tests
# ---------------------------------------------------------------------------

block symbol_follows_the_resolved_signature:
  let base = ExportInfo(
    name: "f",
    params: @[ExportParam(name: "a", kind: etInt32)],
    hasResult: true,
    resultKind: etInt32,
  )
  doAssert signature(base) == "function f(a: int32 scalar byval): int32 scalar"
  var retyped = base
  retyped.params[0].kind = etInt64
  var renamed = base
  renamed.params[0].name = "b"
  var noResult = base
  noResult.hasResult = false
  var aliased = base
  aliased.params[0].nimType = "Num"
  doAssert symbolFor(retyped) != symbolFor(base)
  doAssert symbolFor(renamed) != symbolFor(base)
  doAssert symbolFor(noResult) != symbolFor(base)
  doAssert symbolFor(aliased) == symbolFor(base),
    "an alias of the same type keeps the symbol"
  doAssert symbolFor(base) == "f_" & symbolFor(base)[2 .. ^1].toLowerAscii

block symbol_covers_every_part_of_the_signature:
  # Removing shape, write-back, default, result shape or form from `signature` makes two
  # of these share a symbol.
  let scalar = ExportInfo(
    name: "f",
    form: efFunction,
    params: @[ExportParam(name: "x", kind: etFloat64, shape: vsScalar)],
    hasResult: true,
    resultKind: etFloat64,
    resultShape: vsScalar,
  )
  var asList = scalar
  asList.params[0].shape = vsList
  var asVar = scalar
  asVar.params[0].writeBack = true
  var withDefault = scalar
  withDefault.params[0].default = "1"
  var otherDefault = withDefault
  otherDefault.params[0].default = "2"
  var asMap = scalar
  asMap.form = efMap
  doAssert symbolFor(scalar) != symbolFor(asList), "scalar and list"
  doAssert symbolFor(scalar) != symbolFor(asVar), "var and by-value"
  doAssert symbolFor(scalar) != symbolFor(withDefault), "a default"
  doAssert symbolFor(withDefault) != symbolFor(otherDefault), "a changed default"
  doAssert symbolFor(scalar) != symbolFor(asMap), "function and map"

proc nimCheck(dir, file: string, flags = ""): (string, int) =
  ## Compiles to C without linking: `nim check` skips compile-time file writes.
  let root = currentSourcePath().parentDir.parentDir
  execCmdEx(
    quoteShell(getCurrentCompilerExe()) &
      " c --compileOnly --skipParentCfg --hints:off --warnings:off " & flags & " --path:" &
      quoteShell(root / "src") & " --path:" & quoteShell(root / "deps" / "winim") &
      " --nimcache:" & quoteShell(dir / file & "-cache") & " " &
      quoteShell(dir / file & ".nim")
  )

block separateCompiles:
  # Two compiles in one temporary directory: the second sees only its own export.
  let dir = getTempDir() / "nimvba-texports-" & $getCurrentProcessId()
  createDir(dir)
  writeFile(
    dir / "first.nim",
    "import nimvba/exports\nproc first(a: int32) {.vbaExport.} = discard\n",
  )
  writeFile(
    dir / "second.nim",
    """
import nimvba/[exports, registry]
proc second(a: int32) {.vbaExport.} = discard
static:
  doAssert vbaExports().len == 1, $vbaExports()
""",
  )
  let (o1, c1) = nimCheck(dir, "first")
  doAssert c1 == 0, o1
  let (o2, c2) = nimCheck(dir, "second")
  doAssert c2 == 0, "the second compile saw the first's exports:\n" & o2
  removeDir(dir)

block author_input_in_each_host:
  ## Saw fail first: the tab in the generated comment survived before the underscore.
  ## Without the calling-convention adapter, the inline map did not compile.
  let dir = getTempDir() / "nimvba-texports-doc-" & $getCurrentProcessId()
  createDir(dir)
  defer:
    removeDir(dir)
  writeFile(
    dir / "documented.nim",
    "import nimvba/exports\n" &
      "proc documented(x: float32 = 1.5; y: float64 = 1e300): float64 {.vbaExport.} =\n" &
      "  ## Keeps this comment\t_\n  x.float64 + y\n" &
      "proc mappedValue(x: float64): float64 {.vbaMap, inline.} = x\n",
  )
  let output = dir / "Kit.dll"
  for host in VbaHost:
    let (message, code) = nimCheck(
      dir,
      "documented",
      "--app:lib --os:windows --cpu:amd64 -d:nimvbaHost=" & $host & " -o:" &
        quoteShell(output),
    )
    doAssert code == 0, message
    let bas = readFile(dir / "Kit.bas")
    doAssert "' Keeps this comment _.\r\nPublic Function documented" in bas, $host
    doAssert "Optional ByVal x As Single = 1.5" in bas, $host
    doAssert "Optional ByVal y As Double = 1E+300" in bas, $host
    doAssert "Public Function mappedValue(" in bas, $host

block crossCheckWritesNothing:
  # A Windows-target compile without TEMP or TMP: nothing is written while exports are
  # collected, so nothing can land outside a writable folder.
  let dir = getTempDir() / "nimvba-texports-cross-" & $getCurrentProcessId()
  createDir(dir)
  writeFile(
    dir / "cross.nim",
    "import nimvba/exports\nproc cross(a: int32) {.vbaExport.} = discard\n",
  )
  let saved = (getEnv("TEMP"), getEnv("TMP"))
  delEnv("TEMP")
  delEnv("TMP")
  let (output, code) = nimCheck(dir, "cross", "--os:windows --cpu:amd64")
  putEnv("TEMP", saved[0])
  putEnv("TMP", saved[1])
  doAssert code == 0, output
  removeDir(dir)

block macro_generated_procs_are_callable:
  doAssert nimAdd(2, 3) == 5
  doAssert nimScale(2.0, 3.5) == 7.0

block func_keyword_is_accepted:
  doAssert nimSquare(7) == 49

proc nimCheckEcho(dir, name, source: string): string =
  ## `nim check` of `source` as `<dir>/<name>.nim`; its output, which must say it passed.
  let root = currentSourcePath().parentDir.parentDir
  writeFile(dir / name & ".nim", source)
  let (output, code) = execCmdEx(
    quoteShell(getCurrentCompilerExe()) & " check --hints:off --warnings:off --path:" &
      quoteShell(root / "src") & " --path:" & quoteShell(root / "deps" / "winim") & " " &
      quoteShell(dir / name & ".nim")
  )
  doAssert code == 0, name & ":\n" & output
  output

block symbol_covers_every_form_of_a_real_proc:
  # One export `f` per compile, in each form: no two share a symbol. With the shape, the
  # write-back or the default left out of a real proc's entry, `f(x: float64)` and
  # `f(x: seq[float64])` (or `var`, or two defaults) share one.
  let dir = getTempDir() / "nimvba-texports-forms-" & $getCurrentProcessId()
  createDir(dir)
  const forms = [
    "proc f(x: float64) {.vbaExport.} = discard",
    "proc f(x: seq[float64]) {.vbaExport.} = discard",
    "proc f(x: seq[seq[float64]]) {.vbaExport.} = discard",
    "proc f(x: seq[Cell]) {.vbaExport.} = discard",
    "proc f(x: seq[seq[Cell]]) {.vbaExport.} = discard",
    "proc f(x: Cell) {.vbaExport.} = discard",
    "proc f(x: var seq[float64]) {.vbaExport.} = discard",
    "proc f(x: var Cell) {.vbaExport.} = discard",
    "proc f(x = 1.0) {.vbaExport.} = discard",
    "proc f(x = 2.0) {.vbaExport.} = discard",
    "proc f(x: float64): float64 {.vbaExport.} = x",
    "proc f(x: float64): float64 {.vbaMap.} = x",
    "proc f(x: Cell): Cell {.vbaExport.} = x", "proc f(x: Cell): Cell {.vbaMap.} = x",
    "proc f(): seq[float64] {.vbaExport.} = @[]",
    "proc f(): seq[seq[float64]] {.vbaExport.} = @[]",
    "proc f(): float64 {.vbaExport.} = 0",
  ]
  var symbols: seq[string]
  for i, form in forms:
    let output = nimCheckEcho(
      dir,
      "form" & $i,
      "import nimvba/[cell, exports, registry]\n" & form &
        "\nstatic: echo \"SYMBOL \", vbaExports()[0].symbol\n",
    )
    let at = output.find("SYMBOL ")
    doAssert at >= 0, output
    let symbol = output[at + 7 ..< output.find('\n', at)]
    let same = symbols.find(symbol)
    doAssert same < 0, forms[same] & " and " & form & " share " & symbol
    symbols.add symbol
  removeDir(dir)

block a_cell_may_use_formulas_and_maps_only:
  ## Saw fail first: with `info.cell` set from the form (a function is a formula), `one` is
  ## marked for cells.
  let dir = getTempDir() / "nimvba-texports-cell-" & $getCurrentProcessId()
  createDir(dir)
  discard nimCheckEcho(
    dir, "cells",
    """
import nimvba/[exports, registry]
proc one(x: float64): float64 {.vbaExport.} = x
proc two(x: float64): float64 {.vbaFormula.} = x
proc three(x: float64): float64 {.vbaMap.} = x
proc four(x: float64) {.vbaExport.} = discard
static:
  var marks: seq[bool]
  for e in vbaExports():
    marks.add e.cell
  doAssert marks == @[false, true, true, false], $marks
""",
  )
  removeDir(dir)

block proc_func_and_marker_play_no_part:
  ## Saw fail first: with the formula macro taking only a `proc`, the `func` fixture does not
  ## compile; with a `*` marking a cell function, `marked` is `true` for `exported`.
  let dir = getTempDir() / "nimvba-texports-kinds-" & $getCurrentProcessId()
  createDir(dir)
  discard nimCheckEcho(
    dir, "kinds",
    """
import nimvba/[exports, registry]
proc plain(x: float64): float64 {.vbaFormula.} = x
func pure(x: float64): float64 {.vbaFormula.} = x
proc exported*(x: float64): float64 {.vbaExport.} = x
func hidden(x: float64): float64 {.vbaExport.} = x
proc neither*(x: float64): float64 = x
func alsoNeither(x: float64): float64 = x
static:
  var names: seq[string]
  var marked: seq[bool]
  for e in vbaExports():
    names.add e.name
    marked.add e.cell
  doAssert names == @["plain", "pure", "exported", "hidden"], $names
  doAssert marked == @[true, true, false, false], $marked
""",
  )
  removeDir(dir)

block entries_of_every_form:
  # The list entry of each proc of the example.
  let root = currentSourcePath().parentDir.parentDir
  let dir = getTempDir() / "nimvba-texports-entries-" & $getCurrentProcessId()
  createDir(dir)
  discard nimCheckEcho(
    dir,
    "entries",
    readFile(root / "examples" / "mylib" / "mylib.nim") & """

import nimvba/[registry, types]

static:
  let list = vbaExports()
  doAssert list.len == 6
  let (add, scale, summary, greeting, normal, twin) =
    (list[0], list[1], list[2], list[3], list[4], list[5])
  doAssert add.form == efFunction and add.params[0].shape == vsScalar
  doAssert scale.form == efFunction and scale.params[0].shape == vsTable
  doAssert scale.params[0].kind == etFloat64 and scale.params[0].default == ""
  doAssert scale.params[1].shape == vsScalar and scale.params[1].default == "2"
  doAssert scale.resultShape == vsTable and scale.resultKind == etFloat64
  doAssert summary.params[0].kind == etCell and summary.params[0].shape == vsTable
  doAssert summary.resultKind == etCell and summary.resultShape == vsTable
  doAssert greeting.params[0].shape == vsText and greeting.resultShape == vsText
  doAssert normal.form == efSub and not normal.hasResult
  doAssert normal.params[0].writeBack and normal.params[0].shape == vsTable
  doAssert twin.form == efMap and twin.params[0].kind == etCell
  doAssert twin.params[0].shape == vsCell and twin.resultShape == vsCell
  for e in list:
    doAssert e.symbol == symbolFor(e), e.name
""",
  )
  removeDir(dir)
