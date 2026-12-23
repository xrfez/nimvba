## Under Wine: the example `examples/mylib/mylib.nim` built as `MyLib.dll`; each of its six
## procs is called through its C signature, found by the symbol `MyLib.json` names, and
## `scaleBy` and `twice` run over 200,000 x 96 cells with their times printed.
## Saw fail first: before lists, tables, cells, write-back, defaults and `{.vbaMap.}`, the
## file did not compile.
import std/[assertions, monotimes, strutils, times]
import winim/inc/[objbase, windef]
import nimvba/cell
import formhelp

const
  dll = buildFixture("../../examples/mylib/mylib.nim", "MyLib", "--noMain")
  manifest = staticRead(outDir & "/MyLib.json")

type One = proc(a: ptr VARIANT, r: Out): Status {.stdcall.}

let lib = openFixture(dll, manifest)
var r: VARIANT

block adds:
  let addInts = load[proc(a, b: int32, r: Out): Status {.stdcall.}](lib, "addInts")
  doAssert addInts(2, 3, addr r) == 0
  doAssert r.vt == VT_I4 and r.lVal == 5
  clear(r) # `result` arrives Empty, as the generated VBA's fresh local does

block scales:
  let scaleBy =
    load[proc(a: ptr VARIANT, b: float64, r: Out): Status {.stdcall.}](lib, "scaleBy")
  var v = numberGrid(@[@[1.0, 2.0], @[3.0, 4.0]])
  keeps(v, "scaleBy"):
    doAssert scaleBy(addr v, 2.0, addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_R8)
  doAssert sameCells(
    cellsOf(r), @[@[numberCell(2), numberCell(4)], @[numberCell(6), numberCell(8)]]
  )
  clear(r)
  var bad = grid(@[@[numberCell(1), stringCell("x")]])
  keeps(bad, "scaleBy refused"):
    expectFail(
      scaleBy(addr bad, 2.0, addr r),
      r,
      1,
      "scaleBy: values: row 1, column 2 holds text, expected a number",
    )
  clear(bad)
  clear(v)

block summarizes:
  let summarize = load[One](lib, "summarize")
  var v = grid(
    @[
      @[numberCell(1), stringCell("a")],
      @[emptyCell(), numberCell(2)],
      @[booleanCell(true), errorCell(7)],
    ]
  )
  keeps(v, "summarize"):
    doAssert summarize(addr v, addr r) == 0
  doAssert sameCells(
    cellsOf(r),
    @[@[stringCell("numbers"), numberCell(2)], @[stringCell("rows"), numberCell(3)]],
  )
  clear(r)
  clear(v)

block greets:
  let greet = load[proc(a: ptr uint16, r: Out): Status {.stdcall.}](lib, "greet")
  let name = bstrOf("Jörg 😀")
  doAssert greet(cast[ptr uint16](name), addr r) == 0
  doAssert textOf(r) == "hello, Jörg 😀", textOf(r)
  clear(r)
  SysFreeString(name)
  # (vi) a failure raised on purpose.
  expectFail(greet(nil, addr r), r, 2, "greet: name is empty")

block normalizes:
  let normalizeRows = load[One](lib, "normalizeRows")
  var v = numberGrid(@[@[1.0, 3.0]])
  doAssert normalizeRows(addr v, addr r) == 0
  doAssert sameCells(cellsOf(v), @[@[numberCell(0.25), numberCell(0.75)]])
  clear(v)
  var zero = numberGrid(@[@[1.0, 2.0], @[0.0, 0.0]])
  keeps(zero, "normalizeRows refused"):
    expectFail(
      normalizeRows(addr zero, addr r), r, 2, "normalizeRows: a row sums to zero"
    )
  clear(zero)

block doubles:
  let twice = load[One](lib, "twice")
  var v = grid(@[@[numberCell(1.5), stringCell("x"), emptyCell()]])
  keeps(v, "twice"):
    doAssert twice(addr v, addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[numberCell(3), stringCell("x"), emptyCell()]])
  clear(r)
  clear(v)

proc seconds(started: MonoTime): float64 =
  (getMonoTime() - started).inNanoseconds.float64 / 1e9

block owners_scale:
  # 200,000 x 96 numbers, as a Range's Value2 holds them: a 2-D array of Variants.
  const rows = 200_000
  const cols = 96
  var bounds = [
    SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: 1),
    SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1),
  ]
  var big: VARIANT
  big.vt = VT_ARRAY or VT_VARIANT
  big.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert big.parray != nil
  var data: pointer
  doAssert SafeArrayAccessData(big.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[VARIANT]](data)
  for i in 0 ..< rows * cols:
    slots[i].vt = VT_R8
    slots[i].dblVal = float64(i mod 1000)
  doAssert SafeArrayUnaccessData(big.parray) == 0
  let mode = when defined(release): "release" else: "debug"

  let scaleBy =
    load[proc(a: ptr VARIANT, b: float64, r: Out): Status {.stdcall.}](lib, "scaleBy")
  var started = getMonoTime()
  doAssert scaleBy(addr big, 2.0, addr r) == 0
  let scaleTime = seconds(started)
  doAssert r.vt == (VT_ARRAY or VT_R8) and dims(r) == @[rows, cols]
  doAssert SafeArrayAccessData(r.parray, addr data) == 0
  doAssert cast[ptr UncheckedArray[float64]](data)[rows * cols - 1] ==
    float64((rows * cols - 1) mod 1000) * 2
  doAssert SafeArrayUnaccessData(r.parray) == 0
  clear(r)

  let twice = load[One](lib, "twice")
  started = getMonoTime()
  doAssert twice(addr big, addr r) == 0
  let twiceTime = seconds(started)
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[rows, cols]
  doAssert SafeArrayAccessData(r.parray, addr data) == 0
  let last = cast[ptr UncheckedArray[VARIANT]](data)[rows * cols - 1]
  doAssert last.vt == VT_R8 and last.dblVal == float64((rows * cols - 1) mod 1000) * 2
  doAssert SafeArrayUnaccessData(r.parray) == 0
  clear(r)
  doAssert big.parray.cLocks == 0
  clear(big)
  echo "200000 x 96, test ",
    mode,
    ", DLL release: scaleBy ",
    scaleTime.formatFloat(ffDecimal, 2),
    " s, twice ",
    twiceTime.formatFloat(ffDecimal, 2),
    " s"
