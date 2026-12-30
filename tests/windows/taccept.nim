## Under Wine: the acceptance kit's DLLs. `Accept.dll` judges every shape of `got` Excel can
## produce and digests 200,000 x 96 numbers in time; the same Variant passed twice to `pair`
## ends as the second replacement, as does one typed `Double()` array; `AcceptNext.dll` answers
## `next` with the same symbols; `Bits.dll` is a 32-bit library Windows refuses with error 193;
## `Stale.bas` names a symbol `Stale.dll` lacks; `Gone.dll` is left out. The exports named
## alias, error, lib, ptrsafe and step answer row b-words' values, and a copy of Accept.dll
## freed until gone and overwritten by AcceptNext.dll answers `next` from `version` and `build`.
## Saw fail first: with `AcceptNext` built without `-d:acceptNext`, `next_version` failed;
## with `Stale.bas` built without `-d:sideNew`, `stale_and_gone` failed. With `acceptTwice`
## returning `x`, `doubled_texts` failed `sameCells`; with `texts` writing `"no"`, `makers`
## failed `sameCells`; with `specials` returning zeros, `makers` failed `sameCells`. With row `d-same-typed` absent,
## `same_typed_array_twice` failed `judge("d-same-typed", read) == @["ok", ""]`.
## With the cost size check removed, cost_report failed with "cost accepted shape (0, 1)".
## With `rowMedians` taking the upper middle value for an even count, `row_medians` failed.
## Without its empty-row check, `row_medians` got status 3 for a row with no columns.
import std/[assertions, dynlib, json, monotimes, os, strutils, times]
import winim/inc/[objbase, windef]
import nimvba/[cell, excelnames]
import formhelp
import ../../examples/acceptance/kit
import ../../examples/acceptance/rows
import ../../tools/nimvbacheck/vbamodule
import ../../tools/zigcommand

proc compileC(source, dll, target: string): string {.compileTime.} =
  ## Builds the C file `source` as the Windows library `<outDir>/<dll>` with Zig.
  let cmd =
    zigCc(root, not crossBuild) & " -target " & target & " -shared -o " &
    quoteShell(outDir & "/" & dll) & " " & quoteShell(root & "/" & source)
  let (output, code) = gorgeEx(cmd)
  doAssert code == 0, "build failed:\n" & cmd & "\n" & output
  dll

const
  acceptDll = buildFixture("../../examples/acceptance/accept.nim", "Accept", "--noMain")
  acceptJson = staticRead(outDir & "/Accept.json")
  acceptBas = staticRead(outDir & "/Accept.bas")
  mylibDll = buildFixture("../../examples/mylib/mylib.nim", "MyLib", "--noMain")
  mylibJson = staticRead(outDir & "/MyLib.json")
  mylibBas = staticRead(outDir & "/MyLib.bas")
  nextDll = buildFixture(
    "../../examples/acceptance/accept.nim", "AcceptNext", "--noMain -d:acceptNext"
  )
  nextJson = staticRead(outDir & "/AcceptNext.json")
  side = "../../examples/acceptance/side.nim"
  goneDll = buildFixture(side, "Gone", "--noMain")
  goneBas = staticRead(outDir & "/Gone.bas")
  # Bits.bas from side.nim; then Bits.dll replaced by the 32-bit library.
  bitsBuilt = buildFixture(side, "Bits", "--noMain")
  bitsBas = staticRead(outDir & "/Bits.bas")
  bitsDll = compileC("examples/acceptance/bits32.c", "Bits.dll", "x86-windows-gnu")
  staleDll = buildFixture(side, "Stale", "--noMain")
  staleJson = staticRead(outDir & "/Stale.json")
  newDir = outDir & "/sidenew"
  staleNew = buildFixture(side, "Stale", "--noMain -d:sideNew", newDir)
  staleBas = staticRead(newDir & "/" & staleNew.changeFileExt("bas"))

type
  Check = proc(
    id: ptr uint16,
    got: ptr VARIANT,
    folder: ptr uint16,
    rowSeconds, markSeconds: float64,
    r: Out,
  ): Status {.stdcall.}
  Digest = proc(id: ptr uint16, values: ptr VARIANT, r: Out): Status {.stdcall.}
  Pair = proc(a, b: ptr VARIANT, r: Out): Status {.stdcall.}
  NoArg = proc(r: Out): Status {.stdcall.}

let
  accept = openFixture(acceptDll, acceptJson)
  check = load[Check](accept, "check")
var r: VARIANT

proc judge(id: string, got: var VARIANT, folder = "C:\\Book"): seq[string] =
  ## `check` called as the runner calls it: two texts back, as a list.
  let bid = bstrOf(id)
  let bfolder = bstrOf(folder)
  doAssert check(
    cast[ptr uint16](bid), addr got, cast[ptr uint16](bfolder), 1.0, 0.0, addr r
  ) == 0, "check " & id & ": " & (if r.vt == VT_BSTR: textOf(r) else: "")
  SysFreeString(bid)
  SysFreeString(bfolder)
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[2],
    "two texts, VARTYPE " & $r.vt
  let cells = cellsOf(r)
  clear(r)
  doAssert cells[0][0].kind == ckString and cells[0][1].kind == ckString
  @[cells[0][0].text, cells[0][1].text]

block cost_report:
  let cost =
    load[proc(rows, columns: int32, r: Out): Status {.stdcall.}](accept, "cost")
  doAssert cost(2, 3, addr r) == 0 and r.vt == VT_BSTR, "cost must return a text report"
  let line = textOf(r)
  clear(r)
  doAssert verdict("z-cost", @[@[stringCell(line)]], "", 0, 0).status == "ok", line
  for shape in [(0'i32, 1'i32), (1'i32, 0'i32), (20_001'i32, 1'i32), (1'i32, 97'i32)]:
    doAssert cost(shape[0], shape[1], addr r) == 0 and r.vt == VT_BSTR
    doAssert textOf(r) == "cost needs 1 to 20000 rows and 1 to 96 columns",
      "cost accepted shape " & $shape
    clear(r)

block row_medians:
  # An odd and an even number of columns, each row unsorted; one row; no rows.
  let medians =
    load[proc(table: ptr VARIANT, r: Out): Status {.stdcall.}](accept, "rowMedians")
  proc check(table: seq[seq[float64]], want: seq[float64]) =
    var rows: seq[seq[Cell]]
    for row in table:
      rows.add @[]
      for x in row:
        rows[^1].add numberCell(x)
    var wanted: seq[seq[Cell]]
    for x in want:
      wanted.add @[numberCell(x)]
    var v = grid(rows)
    doAssert medians(addr v, addr r) == 0, "rowMedians " & $table
    doAssert sameCells(cellsOf(r), wanted), $table & ": " & $cellsOf(r)
    clear(r)
    clear(v)

  check(@[@[9.0, 1.0, 4.0], @[-2.0, -8.0, 7.0]], @[4.0, -2.0])
  check(@[@[9.0, 1.0, 4.0, 2.0], @[5.0, 5.0, 8.0, 0.0]], @[3.0, 5.0])
  check(@[@[3.0, 1.0, 2.0]], @[2.0])
  var none = grid(@[])
  doAssert medians(addr none, addr r) == 0, "rowMedians of no rows"
  doAssert dims(r) == @[0, 0], "rowMedians of no rows: " & $dims(r)
  clear(r)
  clear(none)
  var noColumns = grid(@[newSeq[Cell]()])
  let status = medians(addr noColumns, addr r)
  doAssert status == 2, "rowMedians of a row with no columns returned status " & $status
  doAssert textOf(r) == "rowMedians: each row must have at least one column", textOf(r)
  clear(r)
  clear(noColumns)
  var big = doubles(
    20_000,
    96,
    proc(row, c: int): float64 =
      float64(((row * 96 + c) * 7919) mod 100_003),
  )
  let started = getMonoTime()
  doAssert medians(addr big, addr r) == 0
  let seconds = (getMonoTime() - started).inNanoseconds.float64 / 1e9
  doAssert dims(r) == @[20_000, 1], $dims(r)
  clear(r)
  clear(big)
  echo "rowMedians of 20000 x 96: ", seconds.formatFloat(ffDecimal, 3), " s"

block shapes_of_got:
  # Check 7: every shape Excel puts into `got` crosses and is judged.
  var typed = doubles(
    10,
    4,
    proc(r, c: int): float64 =
      float64(3 * (10 * (r + 1) + c + 1)),
  )
  var held = typed.parray
  var typedArg = refToArray(held, VT_R8)
  keeps(typedArg, "a typed Double()"):
    doAssert judge("b-scale", typedArg) == @["ok", ""]
  var plain = doubles(
    10,
    4,
    proc(r, c: int): float64 =
      float64(3 * (10 * (r + 1) + c + 1)),
  )
  doAssert judge("c-scale", plain) == @["ok", ""]
  clear(plain)
  var table = grid(
    @[@[stringCell("numbers"), numberCell(40)], @[stringCell("rows"), numberCell(10)]]
  )
  doAssert judge("b-summarize", table) == @["ok", ""]
  clear(table)
  var text = scalar(stringCell("hello, Jörg 😀"))
  doAssert judge("b-greet", text) == @["ok", ""]
  clear(text)
  var caught = scalar(
    stringCell(
      "ERROR 20001 Gone: Gone.dll was not found beside this " &
        "workbook (C:\\Book\\Gone.dll). Copy it into that folder."
    )
  )
  doAssert judge("i-missing", caught) == @["ok", ""]
  clear(caught)
  var errorValue = scalar(errorCell(0x800A07DF'i32))
  doAssert judge("c-greet", errorValue) == @["ok", ""]
  var empty = scalar(emptyCell())
  let none = judge("c-greet", empty)
  doAssert none == @["FAIL", "row 1, column 1: got Empty, want #VALUE!"], $none
  var list = row(@[stringCell("Double()"), numberCell(0.25), numberCell(0.75)])
  doAssert judge("d-list", list) == @["ok", ""]
  clear(list)
  var longs = row(@[stringCell("Long()"), numberCell(1), numberCell(3)])
  doAssert judge("d-long-kept", longs, "C:\\Other") == @["ok", ""]
  clear(longs)
  # An unknown row is a FAIL, not a VBA error.
  var one = scalar(numberCell(1))
  doAssert judge("b-nothing", one) == @["FAIL", "no row named b-nothing"]
  doAssert SafeArrayDestroy(held) == 0

block digest_in_time:
  # Check 7: 200,000 x 96 numbers in a Double(), compared without building cells.
  let digest = load[Digest](accept, "digest")
  var values = doubles(
    BigRows,
    BigColumns,
    proc(r, c: int): float64 =
      bigValue(r + 1, c + 1),
  )
  let id = bstrOf("z-read")
  let started = getMonoTime()
  doAssert digest(cast[ptr uint16](id), addr values, addr r) == 0
  let seconds = (getMonoTime() - started).inNanoseconds.float64 / 1e9
  doAssert sameCells(
    cellsOf(r),
    @[@[stringCell("digest"), stringCell("z-read"), stringCell("0"), stringCell("")]],
  )
  clear(r)
  SysFreeString(id)
  clear(values)
  echo "digest of 200000 x 96: ", seconds.formatFloat(ffDecimal, 2), " s"
  doAssert seconds < 2, "digest took " & $seconds & " s"

block same_variant_twice:
  # Check 8 (D42): `Accept.pair v, v`. Both replacements are built from the caller's
  # values, then committed in order, so the second one stays (as tmarshal_write's
  # prepareThenCommit pins); no double free.
  let pair = load[Pair](accept, "pair")
  var v = numberGrid(@[@[11.0, 12.0], @[21.0, 22.0]])
  doAssert pair(addr v, addr v, addr r) == 0
  doAssert r.vt == VT_EMPTY
  doAssert sameCells(
    cellsOf(v),
    @[@[numberCell(110), numberCell(120)], @[numberCell(210), numberCell(220)]],
  )
  doAssert judge("d-same", v) == @["ok", ""]
  clear(v)
  var inner = numberGrid(@[@[11.0, 12.0], @[21.0, 22.0]])
  var outer = refTo(inner)
  doAssert pair(addr outer, addr outer, addr r) == 0
  doAssert sameCells(
    cellsOf(inner),
    @[@[numberCell(110), numberCell(120)], @[numberCell(210), numberCell(220)]],
  )
  clear(inner)

block same_typed_array_twice:
  # `Accept.pair dd, dd` with `Dim dd() As Double`: both parameters refer to the one array
  # variable, through one Variant or through one each. The second replacement stays.
  let pair = load[Pair](accept, "pair")
  for oneVariant in [true, false]:
    var typed = doubles(
      2,
      2,
      proc(r, c: int): float64 =
        float64(2 * r + c + 1),
    )
    var held = typed.parray
    var a = refToArray(held, VT_R8)
    var b = refToArray(held, VT_R8)
    let second =
      if oneVariant:
        addr a
      else:
        addr b
    doAssert pair(addr a, second, addr r) == 0
    doAssert r.vt == VT_EMPTY
    var view: VARIANT
    view.vt = VT_ARRAY or VT_R8
    view.parray = held
    let got = cellsOf(view)
    doAssert sameCells(
      got, @[@[numberCell(10), numberCell(20)], @[numberCell(30), numberCell(40)]]
    ), $got
    # What the row's macro reads back: the type name and the four elements.
    var read =
      row(@[stringCell("Double()"), got[0][0], got[0][1], got[1][0], got[1][1]])
    doAssert judge("d-same-typed", read) == @["ok", ""]
    clear(read)
    clear(view)

proc textCall(f: Fixture, name: string): string =
  doAssert load[NoArg](f, name)(addr r) == 0
  result = textOf(r)
  clear(r)

proc symbols(manifest: string): seq[string] =
  for e in parseJson(manifest)["exports"]:
    result.add e["name"].getStr & " " & e["symbol"].getStr

block next_version:
  # Check 11: the DLL copied over Accept.dll answers `next` through the same symbols.
  let next = openFixture(nextDll, nextJson)
  doAssert textCall(accept, "version") == "first"
  doAssert textCall(next, "version") == "next"
  doAssert symbols(acceptJson) == symbols(nextJson)
  for e in parseJson(acceptJson)["exports"]:
    doAssert next.lib.symAddr(e["symbol"].getStr) != nil, e["symbol"].getStr
  doAssert textCall(accept, "where").endsWith("\\Accept.dll"), textCall(accept, "where")
  doAssert textCall(next, "where").endsWith("\\AcceptNext.dll")
  doAssert textCall(accept, "kit").startsWith("commit unknown, built ")

block freed_words:
  # alias, error, lib, ptrsafe and step, each called through its stub with 1: the argument
  # plus 1 to 5, as row b-words expects. Saw fail first: with `lib` returning `error + 4`
  # (accept.nim), this block failed for lib.
  type OneLong = proc(x: int32, r: Out): Status {.stdcall.}
  for i, name in ["alias", "error", "lib", "ptrsafe", "step"]:
    doAssert load[OneLong](accept, name)(1, addr r) == 0, name & ": " & textOf(r)
    doAssert r.vt == VT_I4 and r.lVal == int32(i + 2), name & ": " & $r.lVal
    clear(r)
  var want: seq[seq[Cell]]
  for row in kitRows:
    if row.id == "b-words":
      want = row.expect.cells
  doAssert sameCells(
    want,
    @[@[numberCell(2), numberCell(3), numberCell(4), numberCell(5), numberCell(6)]],
  )

proc LoadLibraryW(
  name: WideCString
): HMODULE {.stdcall, dynlib: "kernel32.dll", importc.}

proc GetLastError(): DWORD {.stdcall, dynlib: "kernel32.dll", importc.}
proc GetModuleHandleW(
  name: WideCString
): HMODULE {.stdcall, dynlib: "kernel32.dll", importc.}

block unload_and_replace:
  # What rows z-swap-first, z-swap-cell and z-freed do, through the stubs: a copy of
  # Accept.dll answers `first` from `version` and `build`, is freed until Windows no longer
  # has it loaded, is overwritten by AcceptNext.dll, and once loaded again answers `next`.
  # Saw fail first: with the file copy left out, `version` answered `first` again.
  let path = getAppDir() / "Swap.dll"
  copyFile(getAppDir() / acceptDll, path)
  var swapped = openFixture(path, acceptJson)
  doAssert textCall(swapped, "version") == "first"
  doAssert textCall(swapped, "build") == "first"
  var frees = 0
  while GetModuleHandleW(newWideCString("Swap.dll")) != 0 and frees < 1000:
    unloadLib(swapped.lib)
    inc frees
  doAssert GetModuleHandleW(newWideCString("Swap.dll")) == 0,
    "still loaded after " & $frees
  copyFile(getAppDir() / nextDll, path)
  swapped = openFixture(path, acceptJson)
  doAssert textCall(swapped, "version") == "next"
  doAssert textCall(swapped, "build") == "next"
  unloadLib(swapped.lib)
  removeFile(path)

block thirty_two_bits:
  # Check 9: Windows refuses Bits.dll with error 193, and it is an i386 library.
  let path = getAppDir() / bitsDll
  doAssert LoadLibraryW(newWideCString(path)) == 0, "Bits.dll loaded"
  doAssert GetLastError() == 193, "error " & $GetLastError()
  let bytes = readFile(path)
  let pe = int(uint32(bytes[0x3C].uint8) or (uint32(bytes[0x3D].uint8) shl 8))
  doAssert bytes[pe ..< pe + 4] == "PE\0\0"
  doAssert (uint16(bytes[pe + 4].uint8) or (uint16(bytes[pe + 5].uint8) shl 8)) == 0x14c
  doAssert bitsBuilt == bitsDll and "Lib \"Bits.dll\"" in bitsBas

block stale_and_gone:
  # Check 10: Stale.bas names an Alias that Stale.dll does not export, and Stale.dll is a
  # library that loads; Gone.bas is there and Gone.dll is not.
  let stale = openFixture(staleDll, staleJson)
  var aliases: seq[string]
  for line in staleBas.splitLines:
    let at = line.find("Alias \"")
    if at >= 0 and not line.continuesWith("nimvba_", at + 7):
      # not the library's own exports
      aliases.add line[at + 7 ..< line.find('"', at + 7)]
  doAssert aliases.len == 1, $aliases
  doAssert stale.lib.symAddr(aliases[0]) == nil, "Stale.dll exports " & aliases[0]
  doAssert load[NoArg](stale, "ping")(addr r) == 0 and r.lVal == 1
  clear(r)
  removeFile(getAppDir() / goneDll)
  doAssert not fileExists(getAppDir() / goneDll)
  doAssert "Lib \"Gone.dll\"" in goneBas

type
  Map = proc(src: ptr VARIANT, r: Out): Status {.stdcall.}
  LibProc = object
    module, name: string
    sub: bool
    minA, maxA: int

func libraryProcs(module, bas: string): seq[LibProc] =
  var seen: seq[string]
  for sig in publicProcs(bas):
    if "Declare" in sig.text:
      continue
    let key = sig.name.toLowerAscii
    if key in seen:
      continue
    seen.add key
    result.add LibProc(
      module: module,
      name: sig.name,
      sub: " Sub " in (" " & sig.text),
      minA: sig.minArgs,
      maxA: sig.maxArgs,
    )

func findProc(procs: seq[LibProc], module, name: string): int =
  result = -1
  for i, p in procs:
    if cmpIgnoreCase(p.module, module) == 0 and cmpIgnoreCase(p.name, name) == 0:
      return i

func formulaNames(text: string): seq[string] =
  var i = 0
  while i < text.len:
    if text[i] != '"':
      inc i
      continue
    inc i
    var lit = ""
    while i < text.len:
      if text[i] == '"':
        inc i
        if i < text.len and text[i] == '"':
          lit.add '"'
          inc i
        else:
          break
      else:
        lit.add text[i]
        inc i
    var j = 0
    while j < lit.len:
      if lit[j] in IdentStartChars:
        let start = j
        while j < lit.len and lit[j] in IdentChars:
          inc j
        if j < lit.len and lit[j] == '(' and lit[start ..< j] notin result:
          result.add lit[start ..< j]
      else:
        inc j

func owners(procs: seq[LibProc], name: string): int =
  var mods: seq[string]
  for p in procs:
    if cmpIgnoreCase(p.name, name) == 0 and p.module notin mods:
      mods.add p.module
  mods.len

func stripQuotes(text: string): string =
  var i = 0
  while i < text.len:
    if text[i] == '"':
      result.add "\"\""
      inc i
      while i < text.len:
        if text[i] == '"':
          inc i
          if i < text.len and text[i] == '"':
            inc i
          else:
            break
        else:
          inc i
    else:
      result.add text[i]
      inc i

func subAsValue(text: string, procs: seq[LibProc]): seq[string] =
  let low = stripQuotes(text).toLowerAscii
  for p in procs:
    if not p.sub:
      continue
    for form in [p.module & "." & p.name, p.module & "_" & p.name]:
      var at = 0
      let want = form.toLowerAscii
      while true:
        let i = low.find(want, at)
        if i < 0:
          break
        var j = i - 1
        while j >= 0 and low[j] in {' ', '\t'}:
          dec j
        if j >= 0 and low[j] == '=':
          result.add form & " is a Sub used as a value"
          break
        at = i + want.len

func nameProblems(runner: string, procs: seq[LibProc]): seq[string] =
  var watched: seq[tuple[module: string, names: seq[string]]]
  for p in procs:
    var found = false
    for m in watched.mitems:
      if cmpIgnoreCase(m.module, p.module) == 0:
        m.names.add p.name
        found = true
    if not found:
      watched.add (module: p.module, names: @[p.name])
  let lines = runner.splitLines
  for m in watched:
    for c in calls(runner, m.module, m.names):
      # `On Error` is the statement, not a call of Accept's `error`, which `calls` cannot tell.
      if cmpIgnoreCase(c.name, "error") == 0 and "On Error " in lines[c.line - 1]:
        continue
      let qualified =
        c.qualified or c.name.toLowerAscii.startsWith(m.module.toLowerAscii & "_")
      if not qualified:
        result.add "unqualified call " & c.name
        continue
      let i = findProc(procs, m.module, c.name)
      if i < 0:
        result.add "no public " & m.module & "." & c.name
        continue
      let p = procs[i]
      if p.maxA >= 0 and (c.args < p.minA or c.args > p.maxA):
        result.add c.name & " has " & $c.args & " arguments, wants " & $p.minA & ".." &
          $p.maxA
  for problem in subAsValue(runner, procs):
    result.add problem
  for name in formulaNames(runner):
    let n = owners(procs, name)
    if n != 1:
      result.add "formula " & name & " is in " & $n & " modules"

block doubled_texts:
  # D44, D49, D4: the DLL's per-cell doubling, including a non-finite result.
  let fn = load[Map](accept, "acceptTwice")
  var src: seq[seq[Cell]]
  for s in kitTexts:
    src.add @[stringCell(s)]
  var g = grid(src)
  doAssert fn(addr g, addr r) == 0
  var want: seq[seq[Cell]]
  for row in kitRows:
    if row.id == "f-text":
      want = row.expect.cells
  doAssert sameCells(cellsOf(r), want)
  clear(r)
  clear(g)
  var big = scalar(numberCell(1e308))
  doAssert fn(addr big, addr r) == 0
  let cell = cellOf(r)
  doAssert cell.kind == ckError and cell.errorCode == 0x800A07F4'i32
  clear(r)
  clear(big)

block makers:
  doAssert load[NoArg](accept, "texts")(addr r) == 0
  doAssert dims(r) == @[14, 1]
  var texts: seq[seq[Cell]]
  for s in kitTexts:
    texts.add @[stringCell(s)]
  doAssert sameCells(cellsOf(r), texts)
  clear(r)
  doAssert load[NoArg](accept, "excelNames")(addr r) == 0
  doAssert dims(r) == @[453]
  for line in cellsOf(r):
    for name in line:
      doAssert name.kind == ckString and isExcelFunction(name.text), $name.kind
  clear(r)
  doAssert load[NoArg](accept, "specials")(addr r) == 0
  doAssert dims(r) == @[1, 3]
  doAssert sameCells(
    cellsOf(r), @[@[numberCell(NaN), numberCell(Inf), numberCell(NegInf)]]
  )
  clear(r)

block names:
  # Check 6: every library call is a public of that module, with a fitting argument count.
  var procs: seq[LibProc]
  procs.add libraryProcs("MyLib", mylibBas)
  procs.add libraryProcs("Accept", acceptBas)
  procs.add libraryProcs("Gone", goneBas)
  procs.add libraryProcs("Bits", bitsBas)
  procs.add libraryProcs("Stale", staleBas)
  for module in ["MyLib", "Accept", "Gone", "Bits", "Stale"]:
    var n = 0
    for p in procs:
      if p.module == module:
        inc n
    doAssert n > 0, module & " has no public procedure"
  let runner = renderRunner(kitRows)
  doAssert nameProblems(runner, procs).len == 0, nameProblems(runner, procs).join("; ")
  doAssert owners(procs, "ping") == 3
  let bare = runner.replace("MyLib.addInts(3, 4)", "addInts(3, 4)")
  doAssert "unqualified call addInts" in nameProblems(bare, procs).join("; ")
  let arity = runner.replace("MyLib.addInts(3, 4)", "MyLib.addInts(3)")
  doAssert "addInts has 1 arguments" in nameProblems(arity, procs).join("; ")
  let asValue = runner.replace("MyLib.normalizeRows v", "got = MyLib.normalizeRows(v)")
  doAssert "Sub used as a value" in nameProblems(asValue, procs).join("; ")
  let clash = runner.replace("=greet(A12)", "=ping(A12)")
  doAssert "formula ping is in 3 modules" in nameProblems(clash, procs).join("; ")
  let missing = runner.replace("=greet(A12)", "=noSuch(A12)")
  doAssert "formula noSuch is in 0 modules" in nameProblems(missing, procs).join("; ")
