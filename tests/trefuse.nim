## Compile-time refusals of `{.vbaExport.}`: `nim check` on one fixture per case.
## Each refused case fails at the proc's line, names the parameter (or "result") and its type,
## and lists every supported type. Aliases and distinct types of a supported type are accepted.
## Saw fail first: with the name-matching macro, uint32 compiled and the alias was refused.
## Removing the refusal in the macro (src/nimvba/exports.nim) makes every refused fixture
## compile; matching the written type name instead of the resolved one refuses `aliases.nim`.
## Removing the -d:danger or the --panics:on check lets `danger.nim` or `panics.nim` compile;
## removing the duplicate-name check lets `duplicate.nim` compile.
## Saw fail first: without the checks-off refusal, `checksOff.nim`, `overflowOff.nim`,
## `boundOff.nim`, `rangeOff.nim` and `releaseChecks.nim` compiled under those switches.
## Saw fail first: before the macro emitted its `when` beside the stub, `objOff.nim`
## compiled: only the global overflow, bound and range switches were seen.
## A seq or Cell result omitted "not supported yet". `typedesc` and `static[int]` were
## refused as a generic proc, without the supported list.

import std/[os, osproc, strutils]

const
  supported = "int16, int32, int64, int, uint8, float32, float64, float, bool, string"
  head = "import nimvba/exports\n\n"
  okProc = "proc ok(a: int32): int32 {.vbaExport.} = a\n"

type Case = object
  name, source, needle, flags: string
  top: string ## text above the import, "" for none
  line: int

proc refused(name, param, typ: string; line = 3; source = ""): Case =
  ## A fixture whose parameter (or result, for `param == ""`) has an unsupported type.
  let what = if param.len == 0: "result" else: "parameter '" & param & "'"
  let src =
    if source.len > 0: source
    elif param.len == 0: "proc bad(): " & typ & " {.vbaExport.} = discard\n"
    else: "proc bad(" & param & ": " & typ & ") {.vbaExport.} = discard\n"
  Case(name: name, source: src, line: line,
    needle: "{.vbaExport.} bad: " & what & " has type " & typ & "; supported: " & supported)

proc notYet(name, param, typ: string; line = 3; source = ""): Case =
  ## A fixture whose parameter is a form a later step of the export builds.
  let src =
    if source.len > 0: source
    else: "proc bad(" & param & ": " & typ & ") {.vbaExport.} = discard\n"
  Case(name: name, source: src, line: line,
    needle: "{.vbaExport.} bad: parameter '" & param & "' has type " & typ &
      ": not supported yet; supported: " & supported)

proc checkOff(name, check, flags: string; line = 3; source = okProc; top = ""): Case =
  ## A DLL fixture whose exported proc `ok` is compiled with `check` off.
  Case(name: name, source: source, top: top, line: line, flags: "--app:lib " & flags,
    needle: "{.vbaExport.} ok: " & check & " is off at this proc")

proc nimCheck(nim, cache, path: string; flags = ""): (string, int) =
  execCmdEx(nim & " check --hints:off --warnings:off " & flags & " --nimcache:" &
    quoteShell(cache) & " " & quoteShell(path))

proc expectRefused(nim, cache, dir: string; c: Case) =
  let path = dir / c.name & ".nim"
  writeFile(path, c.top & head & c.source)
  let (output, code) = nimCheck(nim, cache / c.name, path, c.flags)
  doAssert code != 0, c.name & ".nim compiled:\n" & output
  doAssert c.needle in output, c.name & ".nim missing '" & c.needle & "':\n" & output
  let at = c.name & ".nim(" & $c.line & ", "
  doAssert at in output, c.name & ".nim error not on line " & $c.line & ":\n" & output

proc expectAccepted(nim, cache, dir, name, source: string; flags = "") =
  let path = dir / name & ".nim"
  writeFile(path, head & source)
  let (output, code) = nimCheck(nim, cache / name, path, flags)
  doAssert code == 0, name & ".nim refused:\n" & output

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  let dir = getTempDir() / "nimvba-trefuse-" & $getCurrentProcessId()
  createDir(dir)
  let cache = dir / "cache"
  let nim = quoteShell(getCurrentCompilerExe()) & " --path:" & quoteShell(root / "src") &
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
    refused("object", "p", "Point", 6,
      "type Point = object\n  x: int32\n\nproc bad(p: Point) {.vbaExport.} =\n  discard\n"),
    refused("tuple", "t", "(int32, int32)"),
    refused("enum", "d", "Dir", 5,
      "type Dir = enum\n  north, south\nproc bad(d: Dir) {.vbaExport.} = discard\n"),
    refused("array", "a", "array[4, int32]"),
    refused("openArray", "a", "openArray[int32]"),
    refused("sink", "s", "sink string"),
    refused("distinctBad", "a", "Id", 4,
      "type Id = distinct uint32\nproc bad(a: Id) {.vbaExport.} = discard\n"),
    refused("result", "", "uint32"),
    refused("resultObject", "", "Point", 5,
      "type Point = object\n  x: int32\nproc bad(): Point {.vbaExport.} = discard\n"),
    refused("secondParam", "b", "char", 3, "proc bad(a: int32; b: char) {.vbaExport.} = discard\n"),
    notYet("seq", "a", "seq[float64]"),
    notYet("table", "a", "seq[seq[float64]]"),
    notYet("var", "a", "var int32"),
    notYet("cell", "c", "Cell", 4,
      "import nimvba/cell\nproc bad(c: Cell) {.vbaExport.} = discard\n"),
    Case(name: "seqResult", line: 3,
      source: "proc bad(): seq[float64] {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} bad: result has type seq[float64]: not supported yet; supported: " &
        supported),
    Case(name: "cellResult", line: 4,
      source: "import nimvba/cell\nproc bad(): Cell {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} bad: result has type Cell: not supported yet; supported: " &
        supported),
    refused("typedesc", "a", "typedesc"),
    refused("staticInt", "a", "static[int]"),
    Case(name: "default", line: 3,
      source: "proc bad(a: int32 = 5) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} bad: parameter 'a' has a default value: not supported yet"),
    Case(name: "generic", line: 3,
      source: "proc bad[T](a: T) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} bad: a generic proc cannot be exported"),
    Case(name: "duplicate", line: 4,
      source: "proc addInts(a: int32) {.vbaExport.} = discard\n" &
        "proc AddInts(a: int64) {.vbaExport.} = discard\n",
      needle: "{.vbaExport.} AddInts: another export is already named addInts (VBA names ignore case)"),
    Case(name: "danger", line: 3, flags: "--app:lib -d:danger",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: -d:danger turns off the overflow and index checks"),
    Case(name: "panics", line: 3, flags: "--app:lib --panics:on",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --panics:on makes a Defect end the process (Excel)"),
    Case(name: "checksOff", line: 3, flags: "--app:lib --checks:off",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --overflowChecks:off, --boundChecks:off, --rangeChecks:off"),
    Case(name: "overflowOff", line: 3, flags: "--app:lib --overflowChecks:off",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --overflowChecks:off turns off the checks"),
    Case(name: "boundOff", line: 3, flags: "--app:lib --boundChecks:off",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --boundChecks:off turns off the checks"),
    Case(name: "rangeOff", line: 3, flags: "--app:lib --rangeChecks:off",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --rangeChecks:off turns off the checks"),
    Case(name: "releaseChecks", line: 3, flags: "--app:lib -d:release --checks:off",
      source: "proc ok(a: int32): int32 {.vbaExport.} = a\n",
      needle: "{.vbaExport.} ok: --overflowChecks:off, --boundChecks:off, --rangeChecks:off"),
    checkOff("objOff", "objChecks", "--objChecks:off"),
    checkOff("fieldOff", "fieldChecks", "--fieldChecks:off"),
    checkOff("assertionsOff", "assertions", "--assertions:off"),
    # However the check was turned off: a push above the proc, a push at the top of the
      # module, the bare pragma statement.
    checkOff("pushChecks", "overflowChecks", "", 4, "{.push checks: off.}\n" & okProc),
    checkOff("pushTop", "overflowChecks", "", 6, "proc helper(a: int32): int32 = a\n\n" & okProc,
      "{.push checks: off.}\n"),
    checkOff("pushBound", "boundChecks", "-d:release", 4,
      "{.push boundChecks: off.}\n" & okProc),
    checkOff("bareOverflow", "overflowChecks", "", 4, "{.overflowChecks: off.}\n" & okProc),
    # The error is at the proc's line, not at the pragma's.
    checkOff("wrapped", "overflowChecks", "", 4,
      "{.push checks: off.}\nproc ok(\n    a: int32): int32 {.vbaExport.} = a\n"),
  ]
  for c in cases:
    expectRefused(nim, cache, dir, c)

  # Outside a DLL there is no stub whose catch the switches would take away.
  expectAccepted(nim, cache, dir, "dangerExe", "proc ok(a: int32): int32 {.vbaExport.} = a\n",
    "-d:danger")
  # -d:release and a debug build keep the six checks. What is off only inside the proc's
  # body, or was popped before the proc, is not off at the proc.
  expectAccepted(nim, cache, dir, "releaseLib", okProc, "--app:lib -d:release")
  expectAccepted(nim, cache, dir, "debugLib", okProc, "--app:lib")
  expectAccepted(nim, cache, dir, "pushInBody", "proc ok(a: int32): int32 {.vbaExport.} =\n" &
    "  {.push checks: off.}\n  result = a + 1\n  {.pop.}\n", "--app:lib")
  expectAccepted(nim, cache, dir, "poppedPush", "{.push checks: off.}\n" &
    "proc helper(a: int32): int32 = a + 1\n{.pop.}\n" & okProc, "--app:lib")

  # Every name of the message is accepted, as parameter and as result, and so is no result.
  var all = "proc everything("
  var i = 0
  for t in supported.split(", "):
    if i > 0: all.add "; "
    all.add "p" & $i & ": " & t
    inc i
  all.add ") {.vbaExport.} = discard\n"
  for t in supported.split(", "):
    all.add "proc give_" & t & "(): " & t & " {.vbaExport.} = default(" & t & ")\n"
  all.add "func pure(x: int32): int32 {.vbaExport.} =\n  x\n"
  expectAccepted(nim, cache, dir, "supported", all)

  # An alias or a distinct type of a supported type resolves to its base.
  expectAccepted(nim, cache, dir, "aliases", """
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
""")
  removeDir(dir)

main()
