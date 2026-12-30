## Under Wine: `nimvba_selfcheck` of the DLL built from `examples/mylib/mylib.nim`, called
## with the Variant array the module's `<Name>_SelfCheck` builds, made here by hand.
## Saw fail first: without the export the symbol was not found; without the type test in
## `difference`, `kind_only` got `ok, nimvba <NimvbaVersion>`; without its value test `values` did.
## Printing a LongLong through its Double fails `a_large_long_long_is_shown_exactly` with
## `arrived LongLong 9007199254740992`.
## Subtracting the bounds fails `empty_extreme_bounds` with `got 4294967296`.
import std/[assertions, dynlib]
import winim/inc/[objbase, windef]
import nimvba/[cell, codegen]
import formhelp

const
  dll = buildFixture("../../examples/mylib/mylib.nim", "MyLib", "--noMain")
  manifest = staticRead(outDir & "/MyLib.json")
  ok = "ok, nimvba " & NimvbaVersion

type SelfCheck = proc(probe: ptr VARIANT, r: Out): Status {.stdcall.}

let lib = openFixture(dll, manifest)
let symbol = lib.lib.symAddr("nimvba_selfcheck")
doAssert symbol != nil, "the library exports nimvba_selfcheck"
let selfCheck = cast[SelfCheck](symbol)

proc long(n: int32): VARIANT =
  result.vt = VT_I4
  result.lVal = n

proc longLong(n: int64): VARIANT =
  result.vt = VT_I8
  result.llVal = n

proc double(x: float64): VARIANT =
  scalar(numberCell(x))

proc boolean(b: bool): VARIANT =
  scalar(booleanCell(b))

proc text(s: string): VARIANT =
  scalar(stringCell(s))

proc error(code: int32): VARIANT =
  scalar(errorCell(code))

proc empty(): VARIANT =
  scalar(emptyCell())

proc nullValue(): VARIANT =
  result.vt = VT_NULL

proc newArray(elem: VARTYPE, lens: openArray[int], lo: int32): VARIANT =
  var bounds: array[2, SAFEARRAYBOUND]
  for i, n in lens:
    bounds[i] = SAFEARRAYBOUND(cElements: ULONG(n), lLbound: lo)
  result.vt = VT_ARRAY or elem
  result.parray = SafeArrayCreate(elem, UINT(lens.len), addr bounds[0])
  doAssert result.parray != nil

proc slots(v: VARIANT): ptr UncheckedArray[VARIANT] =
  ## The elements of an array of Variants, in storage order (columns first).
  var data: pointer
  doAssert SafeArrayAccessData(v.parray, addr data) == 0
  doAssert SafeArrayUnaccessData(v.parray) == 0
  cast[ptr UncheckedArray[VARIANT]](data)

proc table(lo = 1'i32): VARIANT =
  ## `Dim t(1 To 2, 1 To 2) As Variant`, as the module fills it.
  result = newArray(VT_VARIANT, [2, 2], lo)
  let s = slots(result)
  s[0] = double(1.5) # (1, 1)
  s[1] = boolean(false) # (2, 1)
  s[2] = text("a") # (1, 2)
  s[3] = long(7) # (2, 2)

proc array1(values: openArray[VARIANT], lo = 0'i32): VARIANT =
  ## Takes over `values`, as `Array(...)` gives them: one dimension, from 0.
  result = newArray(VT_VARIANT, [values.len], lo)
  let s = slots(result)
  for i, v in values:
    s[i] = v

proc probe(lo = 0'i32, tableLo = 1'i32): VARIANT =
  array1(
    [
      long(123456),
      longLong(5_000_000_000),
      double(2.5),
      boolean(true),
      text("Jörg \"quoted\""),
      text(""),
      empty(),
      error(errNA),
      table(tableLo),
    ],
    lo,
  )

proc replace(slot: var VARIANT, value: VARIANT) =
  clear(slot)
  slot = value

proc answer(v: var VARIANT, context: string): string =
  var r: VARIANT
  keeps(v, context):
    let status = selfCheck(addr v, addr r)
    doAssert status == 0, context & ": status " & $status & ": " & textOf(r)
  result = textOf(r)
  clear(r)

proc differs(element: int, value: VARIANT, line: string) =
  ## The probe with `element` (from 1) replaced by `value` is answered with `line`.
  var v = probe()
  replace(slots(v)[element - 1], value)
  let got = answer(v, line)
  doAssert got == line, "got '" & got & "', expected '" & line & "'"
  clear(v)

proc cellDiffers(row, col: int, value: VARIANT, line: string) =
  var v = probe()
  replace(slots(slots(v)[8])[(col - 1) * 2 + row - 1], value)
  let got = answer(v, line)
  doAssert got == line, "got '" & got & "', expected '" & line & "'"
  clear(v)

block the_probe_arrives:
  for (lo, tableLo) in [(0'i32, 1'i32), (1'i32, 0'i32)]:
    var v = probe(lo, tableLo)
    let got = answer(v, "good probe")
    doAssert got == ok, got
    clear(v)

block kind_only:
  differs(1, double(123456), "element 1: expected Long 123456, arrived Double 123456.0")
  differs(
    2,
    double(5e9),
    "element 2: expected LongLong 5000000000, arrived Double 5000000000.0",
  )
  differs(3, long(2), "element 3: expected Double 2.5, arrived Long 2")
  differs(4, long(-1), "element 4: expected Boolean True, arrived Long -1")
  differs(
    5, empty(), "element 5: expected String \"Jörg \"\"quoted\"\"\", arrived Empty"
  )
  differs(6, empty(), "element 6: expected String \"\", arrived Empty")
  differs(7, text(""), "element 7: expected Empty, arrived String \"\"")
  differs(8, long(2042), "element 8: expected Error 2042, arrived Long 2042")

block values:
  differs(1, long(123457), "element 1: expected Long 123456, arrived Long 123457")
  differs(
    2,
    longLong(5_000_000_001),
    "element 2: expected LongLong 5000000000, arrived LongLong 5000000001",
  )
  differs(3, double(2.25), "element 3: expected Double 2.5, arrived Double 2.25")
  differs(4, boolean(false), "element 4: expected Boolean True, arrived Boolean False")
  differs(
    5,
    text("Jorg \"quoted\""),
    "element 5: expected String \"Jörg \"\"quoted\"\"\", " &
      "arrived String \"Jorg \"\"quoted\"\"\"",
  )
  differs(
    6,
    text("a\r\nb"),
    "element 6: expected String \"\", arrived String \"a\\x0D\\x0Ab\"",
  )
  differs(8, error(errValue), "element 8: expected Error 2042, arrived Error 2015")

block a_large_long_long_is_shown_exactly:
  differs(
    2,
    longLong(9007199254740993),
    "element 2: expected LongLong 5000000000, arrived LongLong 9007199254740993",
  )
  differs(
    2,
    longLong(high(int64)),
    "element 2: expected LongLong 5000000000, arrived LongLong 9223372036854775807",
  )

block no_value_to_show:
  differs(7, nullValue(), "element 7: expected Empty, arrived Null")
  differs(1, table(), "element 1: expected Long 123456, arrived array")

block table_element:
  differs(9, double(1), "element 9: expected a 2 x 2 Variant table, arrived Double")
  differs(
    9,
    newArray(VT_R8, [2, 2], 1),
    "element 9: expected a 2 x 2 Variant table, arrived array",
  )
  differs(
    9,
    array1([double(1.5), text("a"), boolean(false), long(7)]),
    "element 9: expected a 2 x 2 Variant table, arrived an array of 1 dimension(s)",
  )
  differs(
    9,
    newArray(VT_VARIANT, [3, 2], 1),
    "element 9: expected a 2 x 2 Variant table, arrived a 3 x 2 table",
  )
  differs(
    9,
    newArray(VT_VARIANT, [2, 3], 1),
    "element 9: expected a 2 x 2 Variant table, arrived a 2 x 3 table",
  )
  cellDiffers(
    1,
    1,
    double(1.25),
    "element 9, row 1, column 1: expected Double 1.5, arrived Double 1.25",
  )
  cellDiffers(
    1,
    2,
    text("b"),
    "element 9, row 1, column 2: expected String \"a\", arrived String \"b\"",
  )
  cellDiffers(
    2,
    1,
    boolean(true),
    "element 9, row 2, column 1: expected Boolean False, arrived Boolean True",
  )
  cellDiffers(
    2, 2, double(7), "element 9, row 2, column 2: expected Long 7, arrived Double 7.0"
  )

block the_first_difference_is_named:
  var v = probe()
  replace(slots(v)[2], double(0.5))
  replace(slots(v)[6], long(0))
  let got = answer(v, "two differences")
  doAssert got == "element 3: expected Double 2.5, arrived Double 0.5", got
  clear(v)

proc refused(v: var VARIANT, message: string) =
  var r: VARIANT
  keeps(v, message):
    expectFail(selfCheck(addr v, addr r), r, 1, "nimvba_selfcheck: probe: " & message)
  clear(v)

block wrong_shapes:
  const wanted = "expected a one-dimensional array of 9 Variants"
  var number = long(9)
  refused(number, wanted)
  var typed = newArray(VT_R8, [9], 0)
  refused(typed, wanted)
  var twoDims = newArray(VT_VARIANT, [9, 1], 0)
  refused(twoDims, wanted)
  var short = array1(
    [
      long(123456),
      longLong(5_000_000_000),
      double(2.5),
      boolean(true),
      text("Jörg \"quoted\""),
      text(""),
      empty(),
      error(errNA),
    ]
  )
  refused(short, wanted & ", got 8")
  var long10 = newArray(VT_VARIANT, [10], 0)
  refused(long10, wanted & ", got 10")
  var r: VARIANT
  expectFail(selfCheck(nil, addr r), r, 1, "nimvba_selfcheck: probe: " & wanted)

block empty_extreme_bounds:
  var v = newArray(VT_VARIANT, [0], low(LONG))
  var r: VARIANT
  expectFail(
    selfCheck(addr v, addr r),
    r,
    1,
    "nimvba_selfcheck: probe: expected a one-dimensional array of 9 Variants, got 0",
  )
  clear(v)
  differs(
    9,
    newArray(VT_VARIANT, [0, 2], low(LONG)),
    "element 9: expected a 2 x 2 Variant table, arrived a 0 x 2 table",
  )
  differs(
    9,
    newArray(VT_VARIANT, [2, 0], low(LONG)),
    "element 9: expected a 2 x 2 Variant table, arrived a 2 x 0 table",
  )

block no_result_variable:
  var v = probe()
  doAssert selfCheck(addr v, nil) == 1
  clear(v)
