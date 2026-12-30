## Under Wine: builds an x64 DLL of `{.vbaExport.}` procs with list, table and `Cell`
## parameters, checks every form in the manifest and calls chosen stubs through its C
## signature, finding each by the symbol the manifest written beside the DLL names.
## Saw fail first: before the macro read lists, tables and cells, `formsfixture.nim` did not
## compile ("parameter 'a' has type seq[float64]: not supported yet"). Reading the argument
## outside `read` (a hand-made view left locked) fails `lock count`; not putting the
## parameter's name in front of marshal.nim's message fails `bad cells` with
## "sumTable: row 2, column 3 holds text, expected a number".
## Before results were written, `grow` and the other result procs were refused ("result has
## type seq[seq[Cell]]: not supported yet"); writing a failed result as an argument error
## (status 1) fails `result_failures` ("status 1, expected 2"). Before write-back, `var`
## parameters were refused; committing each replacement right after preparing it changes
## the first variable before the second is refused (`the first of two: the Variant
## changed`). Before defaults, `scaleBy` (`factor = 2.0`) was refused.
## Turning the text "1,000" into an error for the whole `{.vbaMap.}` call instead of
## `#VALUE!` in its cell fails `worksheet_arithmetic` (`doubled(addr g, addr r) == 0`).
## Calling a number proc on a non-finite input fails `non_finite_map_inputs`. Writing a
## non-finite result as a Double or changing a boundary Double fails `double_map_slots`.
## Swallowing a Defect from a number proc on text fails `per_cell_failures`.
## Saw fail first: passing the authored proc directly to the mapper refused `twice`
## and `doubled` with a calling-convention mismatch. Always adapting it changes the
## proc pointer in `nimcall_mapper_uses_the_original_proc`.
## Reading a typed array or a by-reference element as a plain Variant Double fails
## `typed_and_indirect_map_slots`.
## Text parameters (abi.nim) and text cells (marshal.nim) share one converter: breaking its
## surrogate pairs fails `one_text_conversion` for both.
## Before the built-in exports, `built_in_exports` failed with "the DLL exports
## nimvba_about".
## The old typed-scalar message failed `write_back_cells`, the old locked-array message
## `write_back_failures`.
## Without `boolListOut`, `every_export_form` failed with "bool lacks a list result".
import std/[assertions, dynlib, json, strutils]
import winim/inc/[objbase, windef]
import nimvba/[cell, types]
from nimvba/codegen import NimvbaVersion
from nimvba/exports {.all.} import mapCallback
import formhelp

const
  formsDll = buildFixture("formsfixture.nim", "formsfixture", "--noMain")
  formsManifest = staticRead(outDir & "/formsfixture.json")
  formsModule = staticRead(outDir & "/formsfixture.bas")
  debugDll = buildFixture("formsmore.nim", "formsdebug", "--skipParentCfg --noMain")

type One = proc(a: ptr VARIANT, r: Out): Status {.stdcall.}

let f = openFixture(formsDll, formsManifest)
var r: VARIANT

proc formKey(nimType: string, writeBack, isResult: bool): string =
  result = ""
  var body = nimType
  var place = "param"
  if isResult:
    place = "result"
  elif writeBack or body.startsWith("var "):
    place = "var"
  if body.startsWith("var "):
    body = body[4 .. ^1]
  var shape = "scalar"
  var name = body
  if body.startsWith("seq[seq[") and body.endsWith("]]"):
    shape = "table"
    name = body[8 .. ^3]
  elif body.startsWith("seq[") and body.endsWith("]"):
    shape = "list"
    name = body[4 .. ^2]
  if name == "float":
    name = "float64"
  var known = false
  for t in ExportType:
    if $t == name:
      known = true
  if known:
    result = name & " " & place & " " & shape

proc formLabel(place, shape: string): string =
  if place == "var":
    result = "var " & shape
  elif place == "result":
    result = shape & " result"
  else:
    result = shape & " parameter"

block every_export_form:
  var seen: seq[string] = @[]
  for e in f.manifest["exports"]:
    for p in e["params"]:
      let key = formKey(p["nim"].getStr, p["writeBack"].getBool, false)
      if key.len > 0 and key notin seen:
        seen.add key
    if e["result"].kind != JNull:
      let key = formKey(e["result"]["nim"].getStr, false, true)
      if key.len > 0 and key notin seen:
        seen.add key
  var missing: seq[string] = @[]
  for t in ExportType:
    for shape in ["scalar", "list", "table"]:
      for place in ["param", "var", "result"]:
        let legal =
          if place == "var" and shape == "scalar":
            t == etCell
          else:
            true
        if legal and ($t & " " & place & " " & shape) notin seen:
          missing.add $t & " lacks a " & formLabel(place, shape)
  doAssert missing.len == 0, missing.join("; ")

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
  var typed = doubles(
    2,
    3,
    proc(r, c: int): float64 =
      float64(10 * r + c),
  )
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
  var v = grid(
    @[
      @[numberCell(1), numberCell(2), numberCell(3)],
      @[numberCell(4), numberCell(5), stringCell("x")],
    ]
  )
  keeps(v, "a rejected table"):
    expectFail(
      sumTable(addr v, addr r),
      r,
      1,
      "sumTable: a: row 2, column 3 holds text, expected a number",
    )
  var outer = refTo(v)
  keeps(v, "a rejected table by reference"):
    expectFail(
      sumTable(addr outer, addr r),
      r,
      1,
      "sumTable: a: row 2, column 3 holds text, expected a number",
    )
  clear(v)
  var e = grid(@[@[emptyCell(), numberCell(1)]])
  keeps(e, "an Empty cell"):
    expectFail(
      sumTable(addr e, addr r),
      r,
      1,
      "sumTable: a: row 1, column 1 holds Empty, expected a number",
    )
  clear(e)
  let cellTable = load[One](f, "cellTable")
  var null = grid(@[@[numberCell(1), emptyCell()]])
  var data: pointer
  doAssert SafeArrayAccessData(null.parray, addr data) == 0
  cast[ptr UncheckedArray[VARIANT]](data)[1].vt = VT_NULL
  doAssert SafeArrayUnaccessData(null.parray) == 0
  keeps(null, "a Null cell"):
    expectFail(
      cellTable(addr null, addr r),
      r,
      1,
      "cellTable: a: row 1, column 2 holds " &
        "Null, expected a number, text, a Boolean, an error or Empty",
    )
  clear(null)
  # Text that is not UTF-16 inside a list: status 1, the caller's data untouched.
  var broken = row(@[stringCell("ok"), emptyCell()])
  doAssert SafeArrayAccessData(broken.parray, addr data) == 0
  var lone = [0xD800'u16]
  cast[ptr UncheckedArray[VARIANT]](data)[1].vt = VT_BSTR
  cast[ptr UncheckedArray[VARIANT]](data)[1].bstrVal =
    SysAllocStringLen(addr lone[0], 1)
  doAssert SafeArrayUnaccessData(broken.parray) == 0
  let lists = load[
    proc(a, b, c, d, e, f, g, h, i: ptr VARIANT, r: Out): Status {.stdcall.}
  ](f, "lists")
  var n = row(@[numberCell(1)])
  var t = row(@[booleanCell(true)])
  keeps(broken, "invalid text"):
    expectFail(
      lists(
        addr n,
        addr n,
        addr n,
        addr n,
        addr n,
        addr n,
        addr t,
        addr broken,
        addr n,
        addr r,
      ),
      r,
      1,
      "lists: h: row 1, column 2 holds text that is not valid Unicode",
    )
  clear(broken)
  clear(n)
  clear(t)

block cells:
  let cellText = load[One](f, "cellText")
  for (c, want) in [
    (stringCell("Jörg"), "'Jörg'"),
    (emptyCell(), "empty"),
    (errorCell(-2146826281'i32), "error -2146826281"),
    (booleanCell(true), "true"),
    (numberCell(2.5), "2.5"),
  ]:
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
    expectFail(
      cellText(addr two, addr r),
      r,
      1,
      "cellText: a: expected one value, found 2 rows and 2 columns",
    )
  let cellTable = load[One](f, "cellTable")
  var mixedCells =
    grid(@[@[stringCell("a"), emptyCell()], @[booleanCell(false), errorCell(7)]])
  keeps(mixedCells, "a cell table"):
    doAssert cellTable(addr mixedCells, addr r) == 0
  doAssert textOf(r) == "'a',empty;false,error 7", textOf(r)
  clear(r)
  clear(two)
  clear(mixedCells)

block every_element_type:
  let lists = load[
    proc(a, b, c, d, e, f, g, h, i: ptr VARIANT, r: Out): Status {.stdcall.}
  ](f, "lists")
  var n = row(@[numberCell(1), numberCell(255)])
  var b = row(@[booleanCell(true), booleanCell(false)])
  var s = row(@[stringCell("x"), stringCell("")])
  var c = row(@[stringCell("x"), numberCell(2)])
  doAssert lists(
    addr n, addr n, addr n, addr n, addr n, addr n, addr b, addr s, addr c, addr r
  ) == 0
  doAssert textOf(r) ==
    "@[1, 255]@[1, 255]@[1, 255]@[1, 255]@[1, 255]@[1.0, 255.0]" &
    "@[true, false]@[\"x\", \"\"]@['x', 2.0]", textOf(r)
  clear(r)
  # 256 fits every element type but a byte.
  var big = row(@[numberCell(256)])
  expectFail(
    lists(
      addr n, addr n, addr n, addr n, addr big, addr n, addr b, addr s, addr c, addr r
    ),
    r,
    1,
    "lists: e: row 1, column 1 holds a number that is not a byte",
  )
  let tables = load[
    proc(a, b, c, d, e, f, g, h: ptr VARIANT, r: Out): Status {.stdcall.}
  ](f, "tables")
  var g = numberGrid(@[@[1.0], @[2.0]])
  var gb = grid(@[@[booleanCell(true)], @[booleanCell(false)]])
  var gs = grid(@[@[stringCell("p")], @[stringCell("q")]])
  doAssert tables(
    addr g, addr g, addr g, addr g, addr g, addr g, addr gb, addr gs, addr r
  ) == 0
  doAssert textOf(r) ==
    "@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]@[@[1], @[2]]" &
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
  let mixed = load[
    proc(a: int32, b: ptr VARIANT, c: ptr uint16, r: Out): Status {.stdcall.}
  ](f, "mixed")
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
  NoArg = proc(r: Out): Status {.stdcall.}
  IntArg = proc(a: int32, r: Out): Status {.stdcall.}

block results:
  # D5: a result of its own shape, built without any input.
  let grow = load[IntArg](f, "grow")
  doAssert grow(3, addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[3, 3], $dims(r)
  doAssert sameCells(
    cellsOf(r),
    @[
      @[stringCell("row"), numberCell(1), emptyCell()],
      @[stringCell("row"), numberCell(2), emptyCell()],
      @[stringCell("row"), numberCell(3), emptyCell()],
    ],
  )
  clear(r)
  # Numbers come back as a Double() array.
  doAssert load[NoArg](f, "numbersOut")(addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_R8) and dims(r) == @[2, 2]
  doAssert sameCells(
    cellsOf(r), @[@[numberCell(1.5), numberCell(2)], @[numberCell(3), numberCell(-4)]]
  )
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
  doAssert sameCells(
    cellsOf(r), @[@[stringCell("a"), stringCell("Jörg"), stringCell("")]]
  )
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
  let cells = @[
    @[stringCell("a\0b"), errorCell(-2146826265'i32)],
    @[booleanCell(true), numberCell(-0.5)],
    @[emptyCell(), stringCell("")],
  ]
  var v = grid(cells)
  keeps(v, "a table echoed"):
    doAssert echoTable(addr v, addr r) == 0
  doAssert sameCells(cellsOf(r), cells)
  clear(r)
  clear(v)

block result_failures:
  # A failure while writing is status 2, and `result` holds only the message.
  expectFail(
    load[NoArg](f, "ragged")(addr r), r, 2, "ragged: row 2 has 1 columns, expected 2"
  )
  expectFail(
    load[NoArg](f, "inexact")(addr r),
    r,
    2,
    "inexact: row 1, column 2 holds an integer a double cannot store exactly",
  )
  expectFail(
    load[NoArg](f, "badTexts")(addr r),
    r,
    2,
    "badTexts: row 1, column 2 holds text that is not valid UTF-8",
  )
  doAssert r.vt == VT_EMPTY

type Two = proc(a, b: ptr VARIANT, r: Out): Status {.stdcall.}

block write_back:
  let normalizeRows = load[One](f, "normalizeRows")
  var v = numberGrid(@[@[1.0, 3.0], @[2.0, 2.0]])
  doAssert normalizeRows(addr v, addr r) == 0
  doAssert r.vt == VT_EMPTY
  doAssert v.vt == (VT_ARRAY or VT_R8), "a number table comes back as Double()"
  doAssert sameCells(
    cellsOf(v),
    @[@[numberCell(0.25), numberCell(0.75)], @[numberCell(0.5), numberCell(0.5)]],
  )
  # A raise leaves the caller's variable bit-identical.
  var zero = numberGrid(@[@[1.0, -1.0]])
  keeps(zero, "a raise"):
    expectFail(
      normalizeRows(addr zero, addr r), r, 2, "normalizeRows: a row sums to zero"
    )
  clear(zero)
  # A typed Double() array keeps its type; a by-reference Variant is followed.
  var typed = doubles(
    1,
    2,
    proc(r, c: int): float64 =
      float64(c + 1),
  )
  var held = typed.parray
  var arg = refToArray(held, VT_R8)
  doAssert normalizeRows(addr arg, addr r) == 0
  var view: VARIANT
  view.vt = VT_ARRAY or VT_R8
  view.parray = held
  doAssert sameCells(cellsOf(view), @[@[numberCell(1 / 3), numberCell(2 / 3)]])
  doAssert SafeArrayDestroy(held) == 0
  var inner = numberGrid(@[@[2.0, 2.0]])
  var outer = refTo(inner)
  doAssert normalizeRows(addr outer, addr r) == 0
  doAssert sameCells(cellsOf(inner), @[@[numberCell(0.5), numberCell(0.5)]])
  clear(inner)
  # A list passed to a table parameter comes back as a 1 x 2 Double().
  var list = row(@[numberCell(1), numberCell(3)])
  doAssert normalizeRows(addr list, addr r) == 0
  doAssert list.vt == (VT_ARRAY or VT_R8) and dims(list) == @[1, 2], $dims(list)
  doAssert sameCells(cellsOf(list), @[@[numberCell(0.25), numberCell(0.75)]])
  clear(list)
  # A typed Long() array cannot hold the Doubles: refused, untouched (D40).
  var bounds =
    [SAFEARRAYBOUND(cElements: 1, lLbound: 1), SAFEARRAYBOUND(cElements: 2, lLbound: 1)]
  var longs = SafeArrayCreate(VT_I4, 2, addr bounds[0])
  var data: pointer
  doAssert SafeArrayAccessData(longs, addr data) == 0
  cast[ptr UncheckedArray[int32]](data)[0] = 1
  cast[ptr UncheckedArray[int32]](data)[1] = 3
  doAssert SafeArrayUnaccessData(longs) == 0
  var longArg = refToArray(longs, VT_I4)
  keeps(longArg, "a typed Long() refused"):
    expectFail(
      normalizeRows(addr longArg, addr r),
      r,
      2,
      "normalizeRows: values: a typed " &
        "array cannot hold this value; declare the variable As Variant",
    )
  doAssert SafeArrayDestroy(longs) == 0
  clear(v)

block write_back_cells:
  let appendRow = load[proc(a: ptr VARIANT, b: ptr uint16, r: Out): Status {.stdcall.}](
    f, "appendRow"
  )
  var v = grid(@[@[stringCell("a"), numberCell(1)]])
  let text = bstrOf("b")
  doAssert appendRow(addr v, cast[ptr uint16](text), addr r) == 0
  SysFreeString(text)
  doAssert sameCells(
    cellsOf(v), @[@[stringCell("a"), numberCell(1)], @[stringCell("b"), numberCell(2)]]
  )
  clear(v)
  let setCell = load[One](f, "setCell")
  var c = scalar(numberCell(1))
  doAssert setCell(addr c, addr r) == 0
  doAssert c.vt == VT_R8 and c.dblVal == 2
  var typed = 1.0
  var typedArg: VARIANT
  typedArg.vt = VT_BYREF or VT_R8
  typedArg.pdblVal = addr typed
  keeps(typedArg, "a typed Double refused"):
    expectFail(
      setCell(addr typedArg, addr r),
      r,
      2,
      "setCell: a: a typed scalar cannot be replaced; declare the variable As Variant",
    )
  doAssert typed == 1.0
  var e = scalar(emptyCell())
  doAssert setCell(addr e, addr r) == 0
  doAssert textOf(e) == "was empty"
  clear(e)
  # Write-back keeps a distinct element type.
  let idsBack = load[One](f, "idsBack")
  var ids = row(@[numberCell(3), numberCell(-4)])
  doAssert idsBack(addr ids, addr r) == 0
  doAssert sameCells(cellsOf(ids), @[@[numberCell(6), numberCell(-8)]])
  clear(ids)
  # A result and a write-back in one call.
  let takeAll = load[One](f, "takeAll")
  var nums = row(@[numberCell(1), numberCell(2)])
  doAssert takeAll(addr nums, addr r) == 0
  doAssert r.vt == VT_I4 and r.lVal == 2
  doAssert dims(nums) == @[0]
  clear(nums)

block write_back_failures:
  let raiseAfter = load[One](f, "raiseAfter")
  var v = row(@[numberCell(1)])
  keeps(v, "a raise after a change"):
    expectFail(raiseAfter(addr v, addr r), r, 2, "raiseAfter: changed my mind")
  let defectAfter = load[One](f, "defectAfter")
  keeps(v, "a Defect after a change"):
    doAssert defectAfter(addr v, addr r) == 3
    doAssert textOf(r).startsWith("defectAfter: index 7 not in 0 .. 1"), textOf(r)
    clear(r)
  # A replacement the caller's variable cannot take: a Cell table into a typed Double().
  let appendRow = load[proc(a: ptr VARIANT, b: ptr uint16, r: Out): Status {.stdcall.}](
    f, "appendRow"
  )
  var typed = doubles(
    1,
    2,
    proc(r, c: int): float64 =
      1.0,
  )
  var held = typed.parray
  var arg = refToArray(held, VT_R8)
  keeps(arg, "a typed array refused"):
    expectFail(
      appendRow(addr arg, nil, addr r),
      r,
      2,
      "appendRow: a: a typed array " &
        "cannot hold this value; declare the variable As Variant",
    )
  # A caller's lock survives reading the input and prevents either kind of swap.
  let normalizeRows = load[One](f, "normalizeRows")
  let locked = held
  doAssert SafeArrayLock(locked) == 0
  try:
    for dest in [arg, refTo(typed)]:
      var lockedArg = dest
      keeps(typed, "the caller-locked array"):
        keeps(lockedArg, "the caller-locked argument"):
          expectFail(
            normalizeRows(addr lockedArg, addr r),
            r,
            2,
            "normalizeRows: values: the array is in use, for example by a For Each " &
              "over it; call this after the loop",
          )
  finally:
    doAssert SafeArrayUnlock(locked) == 0
  let raggedBack = load[One](f, "raggedBack")
  var t = numberGrid(@[@[1.0]])
  keeps(t, "a ragged replacement"):
    expectFail(
      raggedBack(addr t, addr r), r, 2, "raggedBack: a: row 2 has 3 columns, expected 1"
    )
  clear(t)
  clear(typed)
  clear(v)

block several_write_backs:
  # D42: the second replacement is refused, so neither variable changes.
  let growBoth = load[Two](f, "growBoth")
  var a = row(@[numberCell(1)])
  var typed = doubles(
    1,
    1,
    proc(r, c: int): float64 =
      1.0,
  )
  var held = typed.parray
  var b = refToArray(held, VT_R8)
  keeps(a, "the first of two"):
    keeps(b, "the second of two"):
      expectFail(
        growBoth(addr a, addr b, addr r),
        r,
        2,
        "growBoth: b: a typed array " &
          "cannot hold this value; declare the variable As Variant",
      )
  var c = grid(@[@[stringCell("old")]])
  doAssert growBoth(addr a, addr c, addr r) == 0
  doAssert sameCells(cellsOf(a), @[@[numberCell(1), numberCell(1)]])
  doAssert sameCells(cellsOf(c), @[@[stringCell("old")], @[stringCell("new")]])
  clear(a)
  clear(c)
  clear(typed)

block defaults:
  # The stub always receives a value; the default is recorded for the VBA module.
  let scaleBy =
    load[proc(a: ptr VARIANT, b: float64, r: Out): Status {.stdcall.}](f, "scaleBy")
  var v = numberGrid(@[@[1.0, -2.0]])
  keeps(v, "scaleBy reads its input"):
    doAssert scaleBy(addr v, 3.0, addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[numberCell(3), numberCell(-6)]])
  clear(r)
  clear(v)
  var got: seq[string]
  for p in f.entry("scaleBy")["params"]:
    got.add p["default"].getStr
  doAssert got == @["", "2"], $got
  got = @[]
  for p in f.entry("defaults")["params"]:
    got.add p["default"].getStr
  doAssert got ==
    @[
      "\"say \"\"hi\"\"\"", "True", "-3", "0.1", "1E+300", "255", "9007199254740992",
      "1.5", "False",
    ], $got

const
  valueError = 0x800A07DF'i32 # #VALUE!
  numError = 0x800A07F4'i32 # #NUM!
  naError = 0x800A07FA'i32 # #N/A

proc ordinaryMap(x: float64): float64 =
  x

block nimcall_mapper_uses_the_original_proc:
  doAssert mapCallback(float64, ordinaryMap) == ordinaryMap

block per_cell:
  let twice = load[One](f, "twice")
  var s = scalar(numberCell(2))
  doAssert twice(addr s, addr r) == 0
  doAssert r.vt == VT_R8 and r.dblVal == 4
  clear(r)
  var t = scalar(stringCell("x"))
  doAssert twice(addr t, addr r) == 0
  doAssert textOf(r) == "x"
  clear(r)
  clear(t)
  let cells = @[
    @[numberCell(1), stringCell("a"), emptyCell()],
    @[errorCell(naError), booleanCell(true), numberCell(-2.5)],
  ]
  var g = grid(cells)
  keeps(g, "a table mapped"):
    doAssert twice(addr g, addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[2, 3]
  doAssert sameCells(
    cellsOf(r),
    @[
      @[numberCell(2), stringCell("a"), emptyCell()],
      @[errorCell(naError), booleanCell(true), numberCell(-5)],
    ],
  )
  clear(r)
  clear(g)
  # One dimension, any lower bound: the same shape back, 1-based.
  var l = row(@[numberCell(3), stringCell("b")], lo = 0)
  doAssert twice(addr l, addr r) == 0
  doAssert dims(r) == @[2]
  doAssert sameCells(cellsOf(r), @[@[numberCell(6), stringCell("b")]])
  clear(r)
  clear(l)
  # A typed Double() array by reference.
  var typed = doubles(
    2,
    2,
    proc(r, c: int): float64 =
      float64(r + 2 * c),
  )
  var held = typed.parray
  var arg = refToArray(held, VT_R8)
  keeps(arg, "a typed table mapped"):
    doAssert twice(addr arg, addr r) == 0
  doAssert sameCells(
    cellsOf(r), @[@[numberCell(0), numberCell(4)], @[numberCell(2), numberCell(6)]]
  )
  clear(r)
  clear(typed)
  var none = row(@[])
  doAssert twice(addr none, addr r) == 0
  doAssert dims(r) == @[0]
  clear(r)
  clear(none)

block worksheet_arithmetic:
  # D4, D44: a cell is used as a number the way `=A1*2` would; what is not a number is
  # #VALUE! in that cell, an error passes through, a result that is not finite is #NUM!.
  let doubled = load[One](f, "doubled")
  var g = grid(
    @[
      @[numberCell(1.5), stringCell(" 12 "), stringCell("1,000")],
      @[emptyCell(), booleanCell(true), errorCell(naError)],
    ]
  )
  keeps(g, "worksheet arithmetic"):
    doAssert doubled(addr g, addr r) == 0
  doAssert sameCells(
    cellsOf(r),
    @[
      @[numberCell(3), numberCell(24), errorCell(valueError)],
      @[numberCell(0), numberCell(2), errorCell(naError)],
    ],
  )
  clear(r)
  clear(g)
  let inverse = load[One](f, "inverse")
  var z = row(@[numberCell(0), numberCell(4)])
  doAssert inverse(addr z, addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[errorCell(numError), numberCell(0.25)]])
  clear(r)
  clear(z)
  for rejected in ["abc", "1e400"]:
    var text = scalar(stringCell(rejected))
    doAssert doubled(addr text, addr r) == 0
    doAssert r.vt == VT_ERROR and r.scode == valueError, rejected
    clear(r)
    clear(text)

block non_finite_map_inputs:
  var l = row(@[numberCell(NaN), numberCell(Inf), numberCell(NegInf)])
  var wrong: seq[string] = @[]
  for name in ["doubled", "inverse"]:
    let transform = load[One](f, name)
    keeps(l, "non-finite input"):
      doAssert transform(addr l, addr r) == 0
    let got = cellsOf(r)[0]
    for i, value in ["NaN", "Inf", "-Inf"]:
      if not sameCell(got[i], errorCell(valueError)):
        wrong.add name & "(" & value & ")"
    clear(r)
  clear(l)
  doAssert wrong.len == 0, "expected #VALUE! from " & wrong.join(", ")

block double_map_slots:
  const
    smallest = cast[float64](1'u64)
    largest = cast[float64](0x7FEFFFFFFFFFFFFF'u64)
  let doubled = load[One](f, "doubled")
  var s = scalar(numberCell(smallest))
  doAssert doubled(addr s, addr r) == 0
  doAssert r.vt == VT_R8 and cast[uint64](r.dblVal) == 2, "scalar subnormal"
  clear(r)
  var l = row(@[numberCell(-0.0), numberCell(smallest), numberCell(largest)], lo = -2)
  doAssert doubled(addr l, addr r) == 0
  doAssert dims(r) == @[3]
  let got = cellsOf(r)[0]
  doAssert got[0].kind == ckNumber and cast[uint64](got[0].number) == (1'u64 shl 63),
    "negative zero keeps its sign"
  doAssert sameCell(got[1], numberCell(smallest * 2)), "list subnormal"
  doAssert sameCell(got[2], errorCell(numError)), "overflow is #NUM!"
  clear(r)
  clear(l)

block typed_and_indirect_map_slots:
  let doubled = load[One](f, "doubled")
  let taggedBits = cast[float64](VT_R8.uint64)
  var typed = doubles(
    2,
    2,
    proc(row, col: int): float64 =
      if row == 0 and col == 0:
        taggedBits
      else:
        float64(2 * col + row),
  )
  var held = typed.parray
  var typedRef = refToArray(held, VT_R8)
  keeps(typedRef, "typed Double map"):
    doAssert doubled(addr typedRef, addr r) == 0
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and
    sameCells(
      cellsOf(r),
      @[@[numberCell(taggedBits * 2), numberCell(4)], @[numberCell(2), numberCell(6)]],
    ), "typed Double elements"
  clear(r)
  clear(typed)
  var value = 7.25
  var l = row(@[numberCell(1.5), emptyCell()])
  var data: pointer
  doAssert SafeArrayAccessData(l.parray, addr data) == 0
  let slot = addr cast[ptr UncheckedArray[VARIANT]](data)[1]
  slot[].vt = VT_BYREF or VT_R8
  slot[].pdblVal = addr value
  doAssert SafeArrayUnaccessData(l.parray) == 0
  var byRef = refTo(l)
  keeps(l, "a by-reference Variant containing a by-reference element"):
    doAssert doubled(addr byRef, addr r) == 0
  doAssert sameCells(cellsOf(r), @[@[numberCell(3), numberCell(14.5)]]),
    "by-reference Double element"
  doAssert value == 7.25
  clear(r)
  clear(l)

block per_cell_failures:
  # D41: a raise inside the proc fails the whole call and names the cell.
  let boomAt = load[One](f, "boomAt")
  var g = grid(@[@[stringCell("a")], @[stringCell("boom")]])
  keeps(g, "a raise in a per-cell proc"):
    expectFail(boomAt(addr g, addr r), r, 2, "boomAt: row 2, column 1: boom")
  clear(g)
  var s = scalar(stringCell("boom"))
  expectFail(boomAt(addr s, addr r), r, 2, "boomAt: the value: boom")
  clear(s)
  let defectAt = load[One](f, "defectAt")
  var l = numberGrid(@[@[0.0, 0.0, 0.0], @[0.0, 5.0, 0.0], @[0.0, 0.0, 0.0]])
  doAssert defectAt(addr l, addr r) == 3
  doAssert textOf(r).startsWith("defectAt: row 2, column 2: index 5 not in 0 .. 0"),
    textOf(r)
  clear(r)
  clear(l)
  for input in [numberCell(5), stringCell("5.")]:
    var value = scalar(input)
    doAssert defectAt(addr value, addr r) == 3
    doAssert textOf(r).startsWith("defectAt: the value: index 5 not in 0 .. 0"),
      textOf(r)
    clear(r)
    clear(value)
  let badCell = load[One](f, "badCell")
  var one = row(@[emptyCell()])
  expectFail(
    badCell(addr one, addr r),
    r,
    2,
    "badCell: row 1, column 1 holds text that is not valid UTF-8",
  )
  clear(one)
  # A value that cannot be a cell is an argument error.
  let twice = load[One](f, "twice")
  var null = row(@[numberCell(1), emptyCell()])
  var data: pointer
  doAssert SafeArrayAccessData(null.parray, addr data) == 0
  cast[ptr UncheckedArray[VARIANT]](data)[1].vt = VT_NULL
  doAssert SafeArrayUnaccessData(null.parray) == 0
  keeps(null, "a Null cell mapped"):
    expectFail(
      twice(addr null, addr r),
      r,
      1,
      "twice: c: row 1, column 2 holds Null, " &
        "expected a number, text, a Boolean, an error or Empty",
    )
  clear(null)

block one_text_conversion:
  # A text parameter, a text cell and a text result go through one conversion: the same
  # UTF-16 gives the same UTF-8 and comes back as the same UTF-16.
  let texts =
    load[proc(a: ptr uint16, b: ptr VARIANT, r: Out): Status {.stdcall.}](f, "texts")
  for s in ["", "a\0b", "Jörg 😀", "\u{FFFF}\u{E000}\u{D7FF}", "\u{10FFFF}"]:
    let a = bstrOf(s)
    var b = row(@[stringCell(s)])
    doAssert texts(cast[ptr uint16](a), addr b, addr r) == 0
    doAssert sameCells(cellsOf(r), @[@[stringCell(s), stringCell(s)]]), s
    clear(r)
    clear(b)
    SysFreeString(a)
  var lone = [0x41'u16, 0xDC00'u16]
  let bad = SysAllocStringLen(addr lone[0], 2)
  var good = row(@[stringCell("x")])
  expectFail(
    texts(cast[ptr uint16](bad), addr good, addr r),
    r,
    1,
    "texts: parameter 'a' is not valid UTF-16 text (unpaired surrogate at character 2)",
  )
  var badCell: VARIANT
  badCell.vt = VT_BSTR
  badCell.bstrVal = bad
  let ok = bstrOf("ok")
  expectFail(
    texts(cast[ptr uint16](ok), addr badCell, addr r),
    r,
    1,
    "texts: b: the value holds text that is not valid Unicode",
  )
  SysFreeString(ok)
  clear(badCell)
  clear(good)

block built_in_exports:
  # Every DLL carries `nimvba_about` and `nimvba_echo`, once however many modules export
  # (this one has two), and neither is in the manifest.
  for e in f.manifest["exports"]:
    doAssert not e["name"].getStr.startsWith("nimvba"), e["name"].getStr
  doAssert f.entry("fromSecond")["symbol"].getStr.startsWith("fromSecond_")
  let about = cast[NoArg](f.lib.symAddr("nimvba_about"))
  doAssert about != nil, "the DLL exports nimvba_about"
  doAssert about(addr r) == 0
  let text = textOf(r)
  clear(r)
  doAssert text.startsWith("built ") and
    text.endsWith(", nimvba " & NimvbaVersion & ", Nim " & NimVersion & ", release"),
    text
  let stamp = text["built ".len ..< text.find(',')]
  doAssert stamp.len == "2026-12-10 12:00:00".len and stamp[4] == '-' and
    stamp[10] == ' ' and stamp[13] == ':', stamp
  # Only `<Name>_SelfCheck`'s Declare names a built-in export.
  doAssert formsModule.count("nimvba_") == 1 and
    "Alias \"nimvba_selfcheck\"" in formsModule, "a built-in export in the VBA module"
  let debug = loadLib(debugDll)
  doAssert debug != nil
  let debugAbout = cast[NoArg](debug.symAddr("nimvba_about"))
  doAssert debugAbout != nil and debugAbout(addr r) == 0
  doAssert textOf(r).endsWith(", debug"), textOf(r)
  clear(r)
  let echo = cast[One](f.lib.symAddr("nimvba_echo"))
  doAssert echo != nil, "the DLL exports nimvba_echo"
  let cells = @[
    @[stringCell("a\0b"), errorCell(naError), emptyCell()],
    @[booleanCell(false), numberCell(-0.0), stringCell("Jörg 😀")],
  ]
  var g = grid(cells, lo = 0)
  keeps(g, "echo of a table"):
    doAssert echo(addr g, addr r) == 0
  doAssert dims(r) == @[2, 3] and sameCells(cellsOf(r), cells)
  clear(r)
  clear(g)
  var l = row(@[numberCell(1), stringCell("x")])
  doAssert echo(addr l, addr r) == 0
  doAssert dims(r) == @[2] and
    sameCells(cellsOf(r), @[@[numberCell(1), stringCell("x")]])
  clear(r)
  clear(l)
  var s = scalar(errorCell(naError))
  doAssert echo(addr s, addr r) == 0
  doAssert r.vt == VT_ERROR and r.scode == naError
  clear(r)
  var e = row(@[emptyCell()])
  var data: pointer
  doAssert SafeArrayAccessData(e.parray, addr data) == 0
  cast[ptr UncheckedArray[VARIANT]](data)[0].vt = VT_NULL
  doAssert SafeArrayUnaccessData(e.parray) == 0
  keeps(e, "echo refused"):
    expectFail(
      echo(addr e, addr r),
      r,
      1,
      "nimvba_echo: value: row 1, column 1 holds " &
        "Null, expected a number, text, a Boolean, an error or Empty",
    )
  clear(e)
