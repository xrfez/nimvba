## Under Wine: builds an x64 DLL of `{.vbaExport.}` procs with list, table and `Cell`
## parameters and calls each stub through its C signature, finding it by the symbol the
## manifest written beside the DLL names.
## Saw fail first: before the macro read lists, tables and cells, `formsfixture.nim` did not
## compile ("parameter 'a' has type seq[float64]: not supported yet"). Reading the argument
## outside `read` (a hand-made view left locked) fails `lock count`; not putting the
## parameter's name in front of marshal.nim's message fails `bad cells` with
## "sumTable: row 2, column 3 holds text, expected a number".
## Before results were written, `grow` and the other result procs were refused ("result has
## type seq[seq[Cell]]: not supported yet"); writing a failed result as an argument error
## (status 1) fails `result_failures`.
import std/[assertions, strutils]
import winim/inc/[objbase, windef]
import nimvba/cell
import formhelp

const
  formsDll = buildFixture("formsfixture.nim", "formsfixture", "--noMain")
  formsManifest = staticRead(outDir & "/formsfixture.json")

type
  One = proc (a: ptr VARIANT; r: Out): Status {.stdcall.}

let f = openFixture(formsDll, formsManifest)
var r: VARIANT

block lists_and_tables:
  let sumList = load[One](f, "sumList")
  var v = row(@[numberCell(1), numberCell(2.5)])
  keeps(v, "a list"):
    doAssert sumList(addr v, addr r) == 0
  doAssert r.vt == VT_R8 and r.dblVal == 3.5, "sumList " & $r.dblVal
  # One value where a list is expected, and a 0-based array.
  var one = scalar(numberCell(4))
  doAssert sumList(addr one, addr r) == 0 and r.dblVal == 4
  var zero = row(@[numberCell(1), numberCell(1)], lo = 0)
  doAssert sumList(addr zero, addr r) == 0 and r.dblVal == 2
  clear(zero)
  # A typed `Double()` array, as VBA passes `Dim a() As Double` by reference.
  let sumTable = load[One](f, "sumTable")
  var typed = doubles(2, 3, proc (r, c: int): float64 = float64(10 * r + c))
  var held = typed.parray
  var arg = refToArray(held, VT_R8)
  keeps(arg, "a typed table"):
    doAssert sumTable(addr arg, addr r) == 0
  doAssert r.dblVal == 36, "sumTable " & $r.dblVal
  # A Variant inside a Variant, by reference.
  var outer = refTo(v)
  keeps(v, "a list by reference"):
    doAssert sumList(addr outer, addr r) == 0 and r.dblVal == 3.5
  let tableShape = load[One](f, "tableShape")
  doAssert tableShape(addr v, addr r) == 0
  doAssert textOf(r) == "1x2", textOf(r)
  clear(r)
  clear(v)
  clear(typed)

block lock_count:
  # Every read ends with the array unlocked, after success and after rejection.
  let sumTable = load[One](f, "sumTable")
  var v = grid(@[@[numberCell(1), stringCell("x")]])
  doAssert sumTable(addr v, addr r) == 1
  clear(r)
  doAssert v.parray.cLocks == 0, "locked after a rejection"
  var good = numberGrid(@[@[1.0, 2.0]])
  doAssert sumTable(addr good, addr r) == 0
  doAssert good.parray.cLocks == 0, "locked after a read"
  clear(v)
  clear(good)

block bad_cells:
  let sumTable = load[One](f, "sumTable")
  var v = grid(@[@[numberCell(1), numberCell(2), numberCell(3)],
    @[numberCell(4), numberCell(5), stringCell("x")]])
  keeps(v, "a rejected table"):
    expectFail(sumTable(addr v, addr r), r, 1,
      "sumTable: a: row 2, column 3 holds text, expected a number")
  var outer = refTo(v)
  keeps(v, "a rejected table by reference"):
    expectFail(sumTable(addr outer, addr r), r, 1,
      "sumTable: a: row 2, column 3 holds text, expected a number")
  clear(v)
  var e = grid(@[@[emptyCell(), numberCell(1)]])
  keeps(e, "an Empty cell"):
    expectFail(sumTable(addr e, addr r), r, 1,
      "sumTable: a: row 1, column 1 holds Empty, expected a number")
  clear(e)
  let cellTable = load[One](f, "cellTable")
  var null = grid(@[@[numberCell(1), emptyCell()]])
  var data: pointer
  doAssert SafeArrayAccessData(null.parray, addr data) == 0
  cast[ptr UncheckedArray[VARIANT]](data)[1].vt = VT_NULL
  doAssert SafeArrayUnaccessData(null.parray) == 0
  keeps(null, "a Null cell"):
    expectFail(cellTable(addr null, addr r), r, 1, "cellTable: a: row 1, column 2 holds " &
      "Null, expected a number, text, a Boolean, an error or Empty")
  clear(null)
  # Text that is not UTF-16 inside a list: status 1, the caller's data untouched.
  var broken = row(@[stringCell("ok"), emptyCell()])
  doAssert SafeArrayAccessData(broken.parray, addr data) == 0
  var lone = [0xD800'u16]
  cast[ptr UncheckedArray[VARIANT]](data)[1].vt = VT_BSTR
  cast[ptr UncheckedArray[VARIANT]](data)[1].bstrVal = SysAllocStringLen(addr lone[0], 1)
  doAssert SafeArrayUnaccessData(broken.parray) == 0
  let lists = load[proc (a, b, c, d, e, f, g, h, i: ptr VARIANT; r: Out): Status {.stdcall.}](
    f, "lists")
  var n = row(@[numberCell(1)])
  var t = row(@[booleanCell(true)])
  keeps(broken, "invalid text"):
    expectFail(lists(addr n, addr n, addr n, addr n, addr n, addr n, addr t, addr broken,
      addr n, addr r), r, 1, "lists: h: row 1, column 2 holds text that is not valid Unicode")
  clear(broken)
  clear(n)
  clear(t)

block cells:
  let cellText = load[One](f, "cellText")
  for (c, want) in [(stringCell("Jörg"), "'Jörg'"), (emptyCell(), "empty"),
      (errorCell(-2146826281'i32), "error -2146826281"), (booleanCell(true), "true"),
      (numberCell(2.5), "2.5")]:
    var v = scalar(c)
    keeps(v, want):
      doAssert cellText(addr v, addr r) == 0
    doAssert textOf(r) == want, textOf(r)
    clear(r)
    clear(v)
  var single = grid(@[@[numberCell(7)]])
  doAssert cellText(addr single, addr r) == 0
  doAssert textOf(r) == "7.0"
  clear(r)
  clear(single)
  var two = grid(@[@[numberCell(1), numberCell(2)], @[numberCell(3), numberCell(4)]])
  keeps(two, "a table for one cell"):
    expectFail(cellText(addr two, addr r), r, 1,
      "cellText: a: expected one value, found 2 rows and 2 columns")
  let cellTable = load[One](f, "cellTable")
  var mixedCells = grid(@[@[stringCell("a"), emptyCell()], @[booleanCell(false),
    errorCell(7)]])
  keeps(mixedCells, "a cell table"):
    doAssert cellTable(addr mixedCells, addr r) == 0
  doAssert textOf(r) == "'a',empty;false,error 7", textOf(r)
  clear(r)
  clear(two)
  clear(mixedCells)

block every_element_type:
  let lists = load[proc (a, b, c, d, e, f, g, h, i: ptr VARIANT; r: Out): Status {.stdcall.}](
    f, "lists")
  var n = row(@[numberCell(1), numberCell(255)])
  var b = row(@[booleanCell(true), booleanCell(false)])
  var s = row(@[stringCell("x"), stringCell("")])
  var c = row(@[stringCell("x"), numberCell(2)])
  doAssert lists(addr n, addr n, addr n, addr n, addr n, addr n, addr b, addr s, addr c,
    addr r) == 0
  doAssert textOf(r) == "@[1, 255]@[1, 255]@[1, 255]@[1, 255]@[1, 255]@[1.0, 255.0]" &
    "@[true, false]@[\"x\", \"\"]@['x', 2.0]", textOf(r)
  clear(r)
  # 256 fits every element type but a byte.
  var big = row(@[numberCell(256)])
  expectFail(lists(addr n, addr n, addr n, addr n, addr big, addr n, addr b, addr s, addr c,
    addr r), r, 1, "lists: e: row 1, column 1 holds a number that is not a byte")
  let tables = load[proc (a, b, c, d, e, f, g, h: ptr VARIANT; r: Out): Status {.stdcall.}](
    f, "tables")
  var g = numberGrid(@[@[1.0], @[2.0]])
  var gb = grid(@[@[booleanCell(true)], @[booleanCell(false)]])
  var gs = grid(@[@[stringCell("p")], @[stringCell("q")]])
  doAssert tables(addr g, addr g, addr g, addr g, addr g, addr g, addr gb, addr gs,
    addr r) == 0
  doAssert textOf(r) == "@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]" &
    "@[@[1.0], @[2.0]]@[@[true], @[false]]@[@[\"p\"], @[\"q\"]]", textOf(r)
  clear(r)
  for v in [n, b, s, c, big, g, gb, gs]:
    var x = v
    clear(x)

block aliases_and_distinct:
  let idSum = load[One](f, "idSum")
  var v = row(@[numberCell(2), numberCell(40)])
  doAssert idSum(addr v, addr r) == 0
  doAssert r.vt == VT_I8 and r.llVal == 42
  clear(v)

block scalars_beside_a_list:
  let mixed = load[proc (a: int32; b: ptr VARIANT; c: ptr uint16; r: Out): Status {.stdcall.}](
    f, "mixed")
  var v = row(@[numberCell(1.5)])
  let text = bstrOf("t")
  doAssert mixed(3, addr v, cast[ptr uint16](text), addr r) == 0
  doAssert textOf(r) == "3 @[1.5] t", textOf(r)
  clear(r)
  SysFreeString(text)
  clear(v)
  # A null pointer where a list is expected is an argument error.
  expectFail(mixed(3, nil, nil, addr r), r, 1, "mixed: b: missing worksheet value")

type
  NoArg = proc (r: Out): Status {.stdcall.}
  IntArg = proc (a: int32; r: Out): Status {.stdcall.}

block results:
  # D5: a result of its own shape, built without any input.
  let grow = load[IntArg](f, "grow")
  doAssert grow(3, addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[3, 3], $dims(r)
  doAssert sameCells(cellsOf(r), @[
    @[stringCell("row"), numberCell(1), emptyCell()],
    @[stringCell("row"), numberCell(2), emptyCell()],
    @[stringCell("row"), numberCell(3), emptyCell()]])
  clear(r)
  # Numbers come back as a Double() array.
  doAssert load[NoArg](f, "numbersOut")(addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_R8) and dims(r) == @[2, 2]
  doAssert sameCells(cellsOf(r), @[@[numberCell(1.5), numberCell(2)],
    @[numberCell(3), numberCell(-4)]])
  clear(r)
  doAssert load[NoArg](f, "noRows")(addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_R8) and dims(r) == @[0, 0], $dims(r)
  clear(r)
  doAssert load[NoArg](f, "listOut")(addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_R8) and dims(r) == @[3]
  doAssert sameCells(cellsOf(r), @[@[numberCell(1), numberCell(2), numberCell(3)]])
  clear(r)
  doAssert load[NoArg](f, "textsOut")(addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[3]
  doAssert sameCells(cellsOf(r), @[@[stringCell("a"), stringCell("Jörg"), stringCell("")]])
  clear(r)
  doAssert load[NoArg](f, "flagsOut")(addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[booleanCell(true)], @[booleanCell(false)]])
  clear(r)
  doAssert load[NoArg](f, "idsOut")(addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[numberCell(5), numberCell(-6)]])
  clear(r)
  let cellOut = load[IntArg](f, "cellOut")
  doAssert cellOut(0, addr r) == 0
  doAssert r.vt == VT_ERROR and r.scode == -2146826281'i32
  clear(r)
  doAssert cellOut(2, addr r) == 0
  doAssert textOf(r) == "cell 2"
  clear(r)
  # A table in, the same table out: every kind of cell, exact.
  let echoTable = load[One](f, "echoTable")
  let cells = @[@[stringCell("a\0b"), errorCell(-2146826265'i32)],
    @[booleanCell(true), numberCell(-0.5)], @[emptyCell(), stringCell("")]]
  var v = grid(cells)
  keeps(v, "a table echoed"):
    doAssert echoTable(addr v, addr r) == 0
  doAssert sameCells(cellsOf(r), cells)
  clear(r)
  clear(v)

block result_failures:
  # A failure while writing is status 2, and `result` holds only the message.
  expectFail(load[NoArg](f, "ragged")(addr r), r, 2, "ragged: row 2 has 1 columns, expected 2")
  expectFail(load[NoArg](f, "inexact")(addr r), r, 2,
    "inexact: row 1, column 2 holds an integer a double cannot store exactly")
  expectFail(load[NoArg](f, "badTexts")(addr r), r, 2,
    "badTexts: row 1, column 2 holds text that is not valid UTF-8")
  doAssert r.vt == VT_EMPTY
