## Under Wine: writes a result into an empty Variant and replaces a caller's
## value only after the replacement is built. Skipping cleanup after a failed
## write, swapping before the build, or writing number arrays as Variants
## hides a broken writer. Applying the typed-array check to a plain Variant
## (direct or by reference) fails replacePlainVariant. Dropping the
## fixed-size refusal on either swap path fails replaceFixed, and dropping
## the element-type check for a never-dimensioned array fails
## replaceNeverDimensioned. Dropping the lock check on either swap path
## fails replaceRejected and replaceAfterBorrow with the wrong message.
## The old locked-array message fails replaceRejected with advice about withBorrow.
## Dropping the 2^63 bound in fitsDouble aborts int64Edges in a debug build.
## Not freeing the old value (VariantClear on the Variant path,
## SafeArrayDestroy on the typed path) fails replaceFreesOld. Dropping
## `commit`'s comparison of a typed array's declared element type swaps a
## Double array into a variable declared `String()` (prepareThenCommit);
## not reading the element type in `prepare` accepts an array whose contents
## contradict its declared type (prepareThenCommit).
## Treating U+0080's lead byte as ASCII fails utf8Boundaries with
## "text is not valid UTF-8".

import std/[assertions, monotimes, times]
import winim/inc/[objbase, psapi, winbase, windef]
import nimvba/[abi, cell, marshal]

type
  Bound = tuple[lo, hi: int32]
  Shot = object
    bytes: array[24, byte]
    hasArray: bool
    cDims: uint16
    features: uint16
    cbElements: uint32
    cLocks: uint32
    pvData: pointer
    bounds: seq[Bound]
    data: seq[byte]

proc arrayOf(v: VARIANT): ptr SAFEARRAY =
  if (v.vt and VT_ARRAY) == 0:
    return nil
  if (v.vt and VT_BYREF) != 0:
    if v.pparray == nil:
      return nil
    return v.pparray[]
  v.parray

proc shot(v: VARIANT): Shot =
  copyMem(addr result.bytes[0], unsafeAddr v, 24)
  let sa = arrayOf(v)
  if sa == nil:
    return
  result.hasArray = true
  result.cDims = sa.cDims
  result.features = sa.fFeatures
  result.cbElements = uint32(sa.cbElements)
  result.cLocks = uint32(sa.cLocks)
  result.pvData = sa.pvData
  let dims = int(sa.cDims)
  result.bounds = newSeq[Bound](dims)
  var count = 1
  for i in 0 ..< dims:
    var lo, hi: LONG
    doAssert SafeArrayGetLBound(sa, UINT(i + 1), addr lo) == 0, "snapshot bound"
    doAssert SafeArrayGetUBound(sa, UINT(i + 1), addr hi) == 0, "snapshot bound"
    result.bounds[i] = (lo, hi)
    if hi < lo:
      count = 0
    elif count > 0:
      count *= int(hi - lo + 1)
  let nbytes = count * int(sa.cbElements)
  if nbytes > 0 and sa.pvData != nil:
    result.data = newSeq[byte](nbytes)
    copyMem(addr result.data[0], sa.pvData, nbytes)

proc same(before, after: Shot, context: string) =
  doAssert before.bytes == after.bytes, context & " variant bytes"
  doAssert before.hasArray == after.hasArray, context & " array presence"
  if not before.hasArray:
    return
  doAssert before.cDims == after.cDims, context & " rank"
  doAssert before.features == after.features, context & " features"
  doAssert before.cbElements == after.cbElements, context & " element size"
  doAssert before.cLocks == after.cLocks, context & " lock count"
  doAssert before.pvData == after.pvData, context & " data pointer"
  doAssert before.bounds == after.bounds, context & " bounds"
  doAssert before.data == after.data, context & " data"

template keeps(v: var VARIANT, context: string, body: untyped) =
  block:
    let before = shot(v)
    block:
      body
    same(before, shot(v), context)

template caught(body: untyped): string =
  var message = ""
  try:
    discard body
    doAssert false, "expected a marshal error"
  except MarshalError as err:
    message = err.msg
  message

template caughtBlock(body: untyped): string =
  var message = ""
  try:
    body
    doAssert false, "expected a marshal error"
  except MarshalError as err:
    message = err.msg
  message

template refusal(context: string, body: untyped): string =
  var message = ""
  try:
    body
    doAssert false, context & ": expected a marshal error"
  except MarshalError as err:
    message = err.msg
  message

proc clear(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear owned value"

proc sameCell(got, want: Cell): bool =
  if got.kind != want.kind:
    return false
  case want.kind
  of ckEmpty:
    true
  of ckNumber:
    got.number == want.number
  of ckBoolean:
    got.boolean == want.boolean
  of ckString:
    got.text == want.text
  of ckError:
    got.errorCode == want.errorCode

proc roundScalar[T](value: T): T =
  var slot: VARIANT
  write[T](addr slot, value)
  withBorrow(addr slot, view):
    result = read[T](view)
  clear(slot)

proc bstrUnits(text: BSTR): seq[uint16] =
  doAssert cast[pointer](text) != nil, "fresh BSTR"
  let n = int(SysStringLen(text))
  result = newSeq[uint16](n)
  if n == 0:
    return
  copyMem(addr result[0], cast[pointer](text), n * 2)

block scalars:
  var slot: VARIANT
  write[int16](addr slot, 32000'i16)
  doAssert slot.vt == VT_I2, "int16 tag"
  doAssert slot.iVal == 32000'i16
  doAssert roundScalar(32000'i16) == 32000'i16
  doAssert roundScalar(-12'i16) == -12'i16
  clear(slot)

  slot = VARIANT()
  write[int32](addr slot, -2000000'i32)
  doAssert slot.vt == VT_I4, "int32 tag"
  doAssert slot.lVal == -2000000'i32
  doAssert roundScalar(-2000000'i32) == -2000000'i32
  clear(slot)

  slot = VARIANT()
  let wide = 9007199254740993'i64
  write[int64](addr slot, wide)
  doAssert slot.vt == VT_I8, "int64 stays a 64-bit integer"
  doAssert slot.llVal == wide
  doAssert roundScalar(wide) == wide
  doAssert roundScalar(low(int64)) == low(int64)
  clear(slot)

  slot = VARIANT()
  write[uint8](addr slot, 255'u8)
  doAssert slot.vt == VT_UI1, "uint8 tag"
  doAssert slot.bVal == 255'u8
  doAssert roundScalar(0'u8) == 0'u8
  doAssert roundScalar(255'u8) == 255'u8
  clear(slot)

  slot = VARIANT()
  write[float32](addr slot, -1.5'f32)
  doAssert slot.vt == VT_R4, "float32 tag"
  doAssert slot.fltVal == -1.5'f32
  doAssert roundScalar(-1.5'f32) == -1.5'f32
  clear(slot)

  slot = VARIANT()
  write[float64](addr slot, 2.25)
  doAssert slot.vt == VT_R8, "float64 tag"
  doAssert slot.dblVal == 2.25
  doAssert roundScalar(2.25) == 2.25
  clear(slot)

  slot = VARIANT()
  write[bool](addr slot, true)
  doAssert slot.vt == VT_BOOL, "bool tag"
  doAssert slot.boolVal == VARIANT_TRUE
  doAssert slot.boolVal.int16 == -1'i16, "true is -1"
  clear(slot)
  slot = VARIANT()
  write[bool](addr slot, false)
  doAssert slot.vt == VT_BOOL
  doAssert slot.boolVal == VARIANT_FALSE
  doAssert slot.boolVal.int16 == 0'i16, "false is 0"
  doAssert roundScalar(true) == true
  doAssert roundScalar(false) == false
  clear(slot)

  slot = VARIANT()
  write[string](addr slot, "a\0b")
  doAssert slot.vt == VT_BSTR, "text tag"
  doAssert bstrUnits(slot.bstrVal) == @[0x0061'u16, 0'u16, 0x0062'u16], "embedded NUL"
  doAssert roundScalar("a\0b") == "a\0b"
  clear(slot)
  slot = VARIANT()
  write[string](addr slot, "")
  doAssert slot.vt == VT_BSTR, "empty text is a BSTR"
  doAssert cast[pointer](slot.bstrVal) != nil
  doAssert SysStringLen(slot.bstrVal) == 0
  doAssert roundScalar("") == ""
  clear(slot)

  slot = VARIANT()
  keeps(slot, "bad utf-8"):
    let msg = caughtBlock:
      write[string](addr slot, "a\xFF")
    doAssert msg == "text is not valid UTF-8", msg
  doAssert slot.vt == VT_EMPTY

  var missing: ptr VARIANT = nil
  let missingMsg = caughtBlock:
    write[int32](missing, 1'i32)
  doAssert missingMsg == "missing result", missingMsg

block cells:
  var slot: VARIANT
  write[Cell](addr slot, emptyCell())
  doAssert slot.vt == VT_EMPTY, "Empty cell"
  doAssert sameCell(roundScalar(emptyCell()), emptyCell())

  write[Cell](addr slot, numberCell(-4.5))
  doAssert slot.vt == VT_R8
  doAssert slot.dblVal == -4.5
  doAssert sameCell(roundScalar(numberCell(-4.5)), numberCell(-4.5))
  clear(slot)

  slot = VARIANT()
  write[Cell](addr slot, booleanCell(true))
  doAssert slot.vt == VT_BOOL
  doAssert slot.boolVal.int16 == -1'i16
  doAssert sameCell(roundScalar(booleanCell(false)), booleanCell(false))
  clear(slot)

  slot = VARIANT()
  write[Cell](addr slot, stringCell("héllo\0"))
  doAssert slot.vt == VT_BSTR
  doAssert sameCell(roundScalar(stringCell("héllo\0")), stringCell("héllo\0"))
  clear(slot)

  slot = VARIANT()
  write[Cell](addr slot, errorCell(errNA))
  doAssert slot.vt == VT_ERROR, "error tag"
  doAssert slot.scode == 0x800A07FA'i32, "#N/A SCODE exact"
  doAssert sameCell(roundScalar(errorCell(errNA)), errorCell(errNA))
  doAssert sameCell(roundScalar(errorCell(errValue)), errorCell(errValue))
  doAssert sameCell(roundScalar(errorCell(0'i32)), errorCell(0'i32))
  doAssert sameCell(roundScalar(errorCell(-7'i32)), errorCell(-7'i32))
  clear(slot)

  slot = VARIANT()
  keeps(slot, "bad cell text"):
    let msg = caughtBlock:
      write[Cell](addr slot, stringCell("\x80"))
    doAssert msg == "text is not valid UTF-8", msg

block occupied:
  var slot: VARIANT
  slot.vt = VT_I4
  slot.lVal = 9
  keeps(slot, "occupied"):
    let msg = caughtBlock:
      write[int32](addr slot, 4'i32)
    doAssert msg == "the result is not empty", msg
  doAssert slot.lVal == 9

proc axis(sa: ptr SAFEARRAY, n: int): tuple[lo, hi: int] =
  var lo, hi: LONG
  doAssert SafeArrayGetLBound(sa, UINT(n), addr lo) == 0, "lower bound"
  doAssert SafeArrayGetUBound(sa, UINT(n), addr hi) == 0, "upper bound"
  (int(lo), int(hi))

proc elemTag(v: VARIANT): VARTYPE =
  doAssert (v.vt and VT_ARRAY) != 0, "fresh array"
  doAssert (v.vt and VT_BYREF) == 0, "owned array"
  doAssert v.parray != nil, "allocated array"
  VARTYPE(v.vt and not VT_ARRAY.uint16)

proc doublesOf(sa: ptr SAFEARRAY, n: int): seq[float64] =
  if n == 0:
    return
  var data: pointer
  doAssert SafeArrayAccessData(sa, addr data) == 0, "lock doubles"
  result = newSeq[float64](n)
  copyMem(addr result[0], data, n * sizeof(float64))
  doAssert SafeArrayUnaccessData(sa) == 0, "unlock doubles"

proc variantAt(sa: ptr SAFEARRAY, index: int): VARIANT =
  var data: pointer
  doAssert SafeArrayAccessData(sa, addr data) == 0, "lock variants"
  result = cast[ptr VARIANT](cast[uint](data) + uint(index) * sizeof(VARIANT).uint)[]
  doAssert SafeArrayUnaccessData(sa) == 0, "unlock variants"

block utf8Boundaries:
  var texts: seq[string]
  var expected: seq[seq[uint16]]
  let ascii = @[0x61'u16, 0x62'u16]
  for (text, units) in [
    ("\x7F", @[0x007F'u16]),
    ("\xC2\x80", @[0x0080'u16]),
    ("\xDF\xBF", @[0x07FF'u16]),
    ("\xE0\xA0\x80", @[0x0800'u16]),
    ("\xEF\xBF\xBF", @[0xFFFF'u16]),
    ("\xF0\x90\x80\x80", @[0xD800'u16, 0xDC00'u16]),
  ]:
    texts.add @[text, "ab" & text, text & "ab"]
    expected.add @[units, ascii & units, units & ascii]
  texts.add @["a\0b", ""]
  expected.add @[@[0x61'u16, 0'u16, 0x62'u16], @[]]

  template checkText(value: VARIANT, want: seq[uint16], context: string) =
    let v = value
    doAssert v.vt == VT_BSTR, context & " tag"
    doAssert bstrUnits(v.bstrVal) == want, context & " UTF-16 units"

  var slot, mapped: VARIANT
  for i, text in texts:
    write[Cell](addr slot, stringCell(text))
    checkText(slot, expected[i], "cell " & $i)
    replace[string](addr slot, text)
    checkText(slot, expected[i], "write-back " & $i)
    abi.putResult(addr slot, text)
    checkText(slot, expected[i], "ABI result " & $i)
    clear(slot)

  write[seq[string]](addr slot, texts)
  for i, units in expected:
    checkText(variantAt(slot.parray, i), units, "list " & $i)
  clear(slot)

  write[seq[seq[string]]](addr slot, @[texts])
  mapCells(
    addr slot,
    addr mapped,
    proc(c: Cell): Cell {.nimcall.} =
      c,
  )
  for i, units in expected:
    checkText(variantAt(slot.parray, i), units, "table " & $i)
    checkText(variantAt(mapped.parray, i), units, "map " & $i)
  clear(mapped)
  clear(slot)

block malformedUtf8:
  var slot: VARIANT
  for (bad, replacements) in [
    ("\x80", 1),
    ("\xF0\x90\x80", 3),
    ("\xC0\xAF", 2),
    ("\xED\xA0\x80", 3),
    ("\xF4\x90\x80\x80", 4),
  ]:
    for prefix in ["", "ab"]:
      var msg = ""
      try:
        abi.putResult(addr slot, prefix & bad)
        clear(slot)
        doAssert false, "strict UTF-8 accepted malformed text"
      except ValueError as err:
        msg = err.msg
      doAssert msg ==
        "the result is not valid UTF-8 text (byte " & $(prefix.len + 1) & ")", msg
      doAssert slot.vt == VT_EMPTY

      var units: seq[uint16]
      for c in prefix:
        units.add uint16(c)
      for i in 0 ..< replacements:
        units.add 0xFFFD'u16
      let text = toBstr(prefix & bad, strict = false)
      try:
        doAssert bstrUnits(text) == units, "lenient UTF-8 units"
      finally:
        SysFreeString(text)
      doAssert abi.fail(addr slot, 2, "f", prefix & bad) == 2
      doAssert slot.vt == VT_BSTR
      doAssert bstrUnits(slot.bstrVal) == @[0x66'u16, 0x3A'u16, 0x20'u16] & units,
        "error text UTF-16 units"
      clear(slot)

proc roundOwned[T](value: T): T =
  var slot: VARIANT
  write[T](addr slot, value)
  withBorrow(addr slot, view):
    result = read[T](view)
  clear(slot)

proc sameCells(got, want: seq[Cell]): bool =
  if got.len != want.len:
    return false
  for i in 0 ..< got.len:
    if not sameCell(got[i], want[i]):
      return false
  true

block vectors:
  var slot: VARIANT
  write[seq[float64]](addr slot, @[1.5, -2.0, 0.0])
  doAssert elemTag(slot) == VT_R8, "number vector is Double"
  doAssert int(SafeArrayGetDim(slot.parray)) == 1
  let span = axis(slot.parray, 1)
  doAssert span.lo == 1 and span.hi == 3, "1-based vector"
  doAssert doublesOf(slot.parray, 3) == @[1.5, -2.0, 0.0]
  doAssert roundOwned(@[1.5, -2.0, 0.0]) == @[1.5, -2.0, 0.0]
  clear(slot)

  slot = VARIANT()
  write[seq[int32]](addr slot, @[1'i32, -4'i32])
  doAssert elemTag(slot) == VT_R8, "int32 vector is Double"
  doAssert doublesOf(slot.parray, 2) == @[1.0, -4.0]
  doAssert roundOwned(@[7'i16, -2'i16]) == @[7'i16, -2'i16]
  doAssert roundOwned(@[9'i32, -3'i32]) == @[9'i32, -3'i32]
  doAssert roundOwned(@[1'u8, 255'u8]) == @[1'u8, 255'u8]
  doAssert roundOwned(@[-1.5'f32, 4.0'f32]) == @[-1.5'f32, 4.0'f32]
  clear(slot)

  slot = VARIANT()
  write[seq[int64]](addr slot, @[1'i64 shl 54, low(int64)])
  doAssert elemTag(slot) == VT_R8, "int64 vector is Double"
  doAssert doublesOf(slot.parray, 2) == @[18014398509481984.0, float64(low(int64))]
  doAssert roundOwned(@[42'i64, -7'i64, 1'i64 shl 53]) == @[
    42'i64, -7'i64, 1'i64 shl 53
  ]
  clear(slot)
  slot = VARIANT()
  keeps(slot, "inexact int64"):
    let msg = caughtBlock:
      write[seq[int64]](addr slot, @[9007199254740993'i64])
    doAssert msg == "row 1, column 1 holds an integer a double cannot store exactly",
      msg

  slot = VARIANT()
  write[seq[float64]](addr slot, newSeq[float64]())
  doAssert slot.vt != VT_EMPTY, "zero rows are an array"
  doAssert elemTag(slot) == VT_R8
  doAssert int(SafeArrayGetDim(slot.parray)) == 1
  let emptySpan = axis(slot.parray, 1)
  doAssert emptySpan.lo == 1 and emptySpan.hi == 0, "zero-length 1-based array"
  clear(slot)

  slot = VARIANT()
  write[seq[bool]](addr slot, @[true, false])
  doAssert elemTag(slot) == VT_VARIANT, "bool vector is Variant"
  doAssert variantAt(slot.parray, 0).vt == VT_BOOL
  doAssert variantAt(slot.parray, 0).boolVal.int16 == -1'i16
  doAssert variantAt(slot.parray, 1).boolVal.int16 == 0'i16
  doAssert roundOwned(@[true, false, true]) == @[true, false, true]
  clear(slot)

  slot = VARIANT()
  write[seq[string]](addr slot, @["a\0b", ""])
  doAssert elemTag(slot) == VT_VARIANT, "text vector is Variant"
  doAssert variantAt(slot.parray, 0).vt == VT_BSTR
  doAssert bstrUnits(variantAt(slot.parray, 0).bstrVal) ==
    @[0x0061'u16, 0'u16, 0x0062'u16]
  doAssert cast[pointer](variantAt(slot.parray, 1).bstrVal) != nil
  doAssert SysStringLen(variantAt(slot.parray, 1).bstrVal) == 0
  doAssert roundOwned(@["a\0b", ""]) == @["a\0b", ""]
  clear(slot)
  slot = VARIANT()
  keeps(slot, "bad vector text"):
    let msg = caughtBlock:
      write[seq[string]](addr slot, @["ok", "a\xFF"])
    doAssert msg == "row 1, column 2 holds text that is not valid UTF-8", msg

  let cells = @[emptyCell(), numberCell(1.25), booleanCell(false), errorCell(-7'i32)]
  doAssert sameCells(roundOwned(cells), cells)

block tables:
  var slot: VARIANT
  write[seq[seq[float64]]](addr slot, @[@[1.0, 2.0], @[3.0, 4.0]])
  doAssert elemTag(slot) == VT_R8, "number table is Double"
  doAssert int(SafeArrayGetDim(slot.parray)) == 2
  let rows = axis(slot.parray, 1)
  let cols = axis(slot.parray, 2)
  doAssert rows.lo == 1 and rows.hi == 2, "1-based rows"
  doAssert cols.lo == 1 and cols.hi == 2, "1-based columns"
  doAssert doublesOf(slot.parray, 4) == @[1.0, 3.0, 2.0, 4.0], "column-major"
  doAssert roundOwned(@[@[1.0, 2.0], @[3.0, 4.0]]) == @[@[1.0, 2.0], @[3.0, 4.0]]
  doAssert roundOwned(@[@[1'i16, 2'i16], @[3'i16, 4'i16]]) ==
    @[@[1'i16, 2'i16], @[3'i16, 4'i16]]
  doAssert roundOwned(@[@[1'i32], @[2'i32]]) == @[@[1'i32], @[2'i32]]
  doAssert roundOwned(@[@[1'u8, 2'u8]]) == @[@[1'u8, 2'u8]]
  doAssert roundOwned(@[@[1.5'f32, -2.0'f32]]) == @[@[1.5'f32, -2.0'f32]]
  clear(slot)

  slot = VARIANT()
  keeps(slot, "ragged"):
    let msg = caughtBlock:
      write[seq[seq[int32]]](addr slot, @[@[1'i32, 2'i32, 3'i32], @[4'i32]])
    doAssert msg == "row 2 has 1 columns, expected 3", msg

  slot = VARIANT()
  write[seq[seq[float64]]](addr slot, newSeq[seq[float64]]())
  doAssert slot.vt != VT_EMPTY, "zero-row table is an array"
  doAssert int(SafeArrayGetDim(slot.parray)) == 2
  let noRows = axis(slot.parray, 1)
  let noCols = axis(slot.parray, 2)
  doAssert noRows.lo == 1 and noRows.hi == 0, "zero rows"
  doAssert noCols.lo == 1 and noCols.hi == 0, "zero columns"
  clear(slot)

  slot = VARIANT()
  write[seq[seq[string]]](
    addr slot, @[newSeq[string](), newSeq[string](), newSeq[string]()]
  )
  doAssert int(SafeArrayGetDim(slot.parray)) == 2
  let emptyRows = axis(slot.parray, 1)
  let emptyCols = axis(slot.parray, 2)
  doAssert emptyRows.lo == 1 and emptyRows.hi == 3, "rows of an empty table"
  doAssert emptyCols.lo == 1 and emptyCols.hi == 0, "rows x 0"
  clear(slot)

  slot = VARIANT()
  write[seq[seq[bool]]](addr slot, @[@[true], @[false]])
  doAssert elemTag(slot) == VT_VARIANT, "bool table is Variant"
  doAssert roundOwned(@[@[true, false], @[false, true]]) ==
    @[@[true, false], @[false, true]]
  clear(slot)
  doAssert roundOwned(@[@["a\0", "b"], @["", "c"]]) == @[@["a\0", "b"], @["", "c"]]

  let grid = @[
    @[emptyCell(), numberCell(-4.5)],
    @[stringCell("héllo\0"), errorCell(0x800A07DF'i32)],
  ]
  var got = roundOwned(grid)
  doAssert got.len == 2 and got[0].len == 2
  doAssert sameCell(got[0][0], grid[0][0])
  doAssert sameCell(got[0][1], grid[0][1])
  doAssert sameCell(got[1][0], grid[1][0])
  doAssert sameCell(got[1][1], grid[1][1])

  slot = VARIANT()
  keeps(slot, "inexact table"):
    let msg = caughtBlock:
      write[seq[seq[int64]]](
        addr slot, @[@[1'i64, 2'i64], @[3'i64, 9007199254740993'i64]]
      )
    doAssert msg == "row 2, column 2 holds an integer a double cannot store exactly",
      msg

  slot = VARIANT()
  keeps(slot, "bad table text"):
    let msg = caughtBlock:
      write[seq[seq[string]]](addr slot, @[@["ok"], @["ok"], @["a\xFF"]])
    doAssert msg == "row 3, column 1 holds text that is not valid UTF-8", msg

block int64Edges:
  # 2^63 - 512 and above round to 2^63, outside int64: converting back is
  # undefined, and a debug build aborts on it. They must be refused.
  let inexact = "holds an integer a double cannot store exactly"
  for big in [high(int64), high(int64) - 511, 1'i64 shl 62 + (1'i64 shl 62 - 512)]:
    var slot: VARIANT
    keeps(slot, "int64 " & $big):
      let msg = refusal("int64 " & $big):
        write[seq[int64]](addr slot, @[0'i64, big])
      doAssert msg == "row 1, column 2 " & inexact, msg
    keeps(slot, "int64 table " & $big):
      let msg = refusal("int64 table " & $big):
        write[seq[seq[int64]]](addr slot, @[@[0'i64], @[big]])
      doAssert msg == "row 2, column 1 " & inexact, msg
  var slot: VARIANT
  write[seq[int64]](addr slot, @[low(int64), high(int64) - 1023])
  doAssert doublesOf(slot.parray, 2) ==
    @[-9.223372036854775808e18, 9.223372036854774784e18]
  clear(slot)

const mode =
  when defined(danger):
    "danger"
  elif defined(release):
    "release"
  else:
    "debug"

proc seconds(started: MonoTime): float64 =
  (getMonoTime() - started).inNanoseconds.float64 / 1e9

block measureWrite:
  var table = newSeq[seq[float64]](200_000)
  for r in 0 ..< table.len:
    table[r] = newSeq[float64](96)
  table[0][0] = 1.0
  table[^1][^1] = -1.0
  var slot: VARIANT
  let started = getMonoTime()
  write[seq[seq[float64]]](addr slot, table)
  echo "200000x96 Double() write, ", mode, " build: ", seconds(started), " seconds"
  doAssert elemTag(slot) == VT_R8, "measured table is Double"
  doAssert int(SafeArrayGetDim(slot.parray)) == 2
  let measuredRows = axis(slot.parray, 1)
  let measuredCols = axis(slot.parray, 2)
  doAssert measuredRows.lo == 1 and measuredRows.hi == 200_000
  doAssert measuredCols.lo == 1 and measuredCols.hi == 96
  clear(slot)

  var flags = newSeq[seq[bool]](200_000)
  for r in 0 ..< flags.len:
    flags[r] = newSeq[bool](96)
  flags[1][2] = true
  let flagsStarted = getMonoTime()
  write[seq[seq[bool]]](addr slot, flags)
  echo "200000x96 Variant write, ", mode, " build: ", seconds(flagsStarted), " seconds"
  doAssert elemTag(slot) == VT_VARIANT, "measured table is Variant"
  doAssert variantAt(slot.parray, 2 * 200_000 + 1).boolVal.int16 == -1'i16
  doAssert variantAt(slot.parray, 2 * 200_000).boolVal.int16 == 0'i16
  clear(slot)

block cleanup:
  var slot: VARIANT
  keeps(slot, "bad text in row 3"):
    let msg = caughtBlock:
      write[seq[seq[string]]](addr slot, @[@["one"], @["two\0"], @["a\xFF"]])
    doAssert msg == "row 3, column 1 holds text that is not valid UTF-8", msg
  write[int32](addr slot, 5'i32)
  doAssert slot.vt == VT_I4 and slot.lVal == 5, "slot usable after a failed write"
  clear(slot)

  slot = VARIANT()
  keeps(slot, "ragged row"):
    let msg = caughtBlock:
      write[seq[seq[float64]]](addr slot, @[@[1.0, 2.0], @[3.0], @[4.0, 5.0]])
    doAssert msg == "row 2 has 1 columns, expected 2", msg
  write[seq[float64]](addr slot, @[8.0])
  doAssert elemTag(slot) == VT_R8
  clear(slot)

block replaceScalar:
  var slot: VARIANT
  slot.vt = VT_I4
  slot.lVal = 11
  replace[string](addr slot, "héllo\0")
  doAssert slot.vt == VT_BSTR
  doAssert bstrUnits(slot.bstrVal) ==
    @[0x0068'u16, 0x00E9'u16, 0x006C'u16, 0x006C'u16, 0x006F'u16, 0'u16]
  doAssert roundOwned("héllo\0") == "héllo\0"
  clear(slot)

  slot = VARIANT()
  slot.vt = VT_BSTR
  slot.bstrVal = SysAllocStringLen(nil, 1)
  doAssert cast[pointer](slot.bstrVal) != nil
  replace[seq[float64]](addr slot, @[1.5, 2.5])
  doAssert elemTag(slot) == VT_R8
  doAssert doublesOf(slot.parray, 2) == @[1.5, 2.5]
  clear(slot)

  var inner: VARIANT
  inner.vt = VT_I2
  inner.iVal = 4
  var outer: VARIANT
  outer.vt = VT_BYREF or VT_VARIANT
  outer.pvarVal = addr inner
  replace[bool](addr outer, true)
  doAssert inner.vt == VT_BOOL
  doAssert inner.boolVal.int16 == -1'i16
  doAssert outer.vt == (VT_BYREF or VT_VARIANT)

  var missing: ptr VARIANT = nil
  let missingMsg = caughtBlock:
    replace[int32](missing, 1'i32)
  doAssert missingMsg == "missing worksheet value", missingMsg

block replaceArrays:
  var slot: VARIANT
  write[seq[string]](addr slot, @["keep", "me"])
  let oldText = slot.parray
  replace[seq[string]](addr slot, @["c", "d", "e"])
  doAssert slot.parray != oldText
  doAssert elemTag(slot) == VT_VARIANT
  doAssert roundOwned(@["c", "d", "e"]) == @["c", "d", "e"]
  clear(slot)

  slot = VARIANT()
  write[seq[seq[float64]]](addr slot, @[@[1.0, 2.0], @[3.0, 4.0]])
  replace[seq[seq[int32]]](addr slot, @[@[5'i32, 6'i32], @[7'i32, 8'i32]])
  doAssert elemTag(slot) == VT_R8
  doAssert doublesOf(slot.parray, 4) == @[5.0, 7.0, 6.0, 8.0]
  doAssert roundOwned(@[@[5'i32, 6'i32], @[7'i32, 8'i32]]) ==
    @[@[5'i32, 6'i32], @[7'i32, 8'i32]]
  clear(slot)

  slot = VARIANT()
  write[seq[bool]](addr slot, @[false])
  replace[seq[seq[bool]]](addr slot, @[@[true, false], @[false, true]])
  doAssert elemTag(slot) == VT_VARIANT
  doAssert int(SafeArrayGetDim(slot.parray)) == 2
  doAssert roundOwned(@[@[true, false], @[false, true]]) ==
    @[@[true, false], @[false, true]]
  clear(slot)

  var owned: VARIANT
  write[seq[float64]](addr owned, @[1.5, 2.5])
  var byref: VARIANT
  byref.vt = VT_BYREF or VT_ARRAY or VT_R8
  byref.pparray = addr owned.parray
  let oldArray = owned.parray
  replace[seq[int64]](addr byref, @[9'i64, 8'i64, 7'i64])
  doAssert owned.parray != oldArray
  doAssert owned.parray != nil
  doAssert byref.vt == (VT_BYREF or VT_ARRAY or VT_R8)
  doAssert doublesOf(owned.parray, 3) == @[9.0, 8.0, 7.0]
  withBorrow(addr byref, view):
    doAssert read[seq[float64]](view) == @[9.0, 8.0, 7.0]
  clear(owned)

  owned = VARIANT()
  write[seq[seq[float64]]](addr owned, @[@[1.0], @[2.0]])
  byref = VARIANT()
  byref.vt = VT_BYREF or VT_ARRAY or VT_R8
  byref.pparray = addr owned.parray
  replace[seq[seq[float64]]](addr byref, @[@[3.0, 4.0], @[5.0, 6.0]])
  doAssert int(SafeArrayGetDim(owned.parray)) == 2
  doAssert doublesOf(owned.parray, 4) == @[3.0, 5.0, 4.0, 6.0]
  clear(owned)

proc boxed(inner: var VARIANT): VARIANT =
  result.vt = VT_BYREF or VT_VARIANT
  result.pvarVal = addr inner

block replacePlainVariant:
  # A plain Variant, direct or boxed by reference, takes any new value: the
  # element-type check of a typed array must not reach it.
  let cells = @[
    @[Cell(kind: ckString, text: "a"), Cell(kind: ckNumber, number: 2.0)],
    @[Cell(kind: ckEmpty), Cell(kind: ckBoolean, boolean: true)],
  ]
  let numbers = @[@[1.0, 2.0, 3.0], @[4.0, 5.0, 6.0]]
  for byRef in [false, true]:
    var slot: VARIANT
    write[seq[seq[Cell]]](addr slot, cells)
    var outer = boxed(slot)
    let target =
      if byRef:
        addr outer
      else:
        addr slot
    replace[seq[seq[float64]]](target, numbers)
    doAssert elemTag(slot) == VT_R8, "Value2 array becomes Double()"
    doAssert doublesOf(slot.parray, 6) == @[1.0, 4.0, 2.0, 5.0, 3.0, 6.0]
    clear(slot)

    slot = VARIANT()
    write[seq[float64]](addr slot, @[1.5, 2.5])
    replace[string](target, "text")
    doAssert slot.vt == VT_BSTR, "Double() becomes text"
    doAssert roundOwned("text") == "text"
    clear(slot)

    slot = VARIANT()
    write[seq[float64]](addr slot, @[1.5, 2.5])
    replace[seq[seq[Cell]]](target, cells)
    doAssert elemTag(slot) == VT_VARIANT, "Double() becomes a table of cells"
    doAssert int(SafeArrayGetDim(slot.parray)) == 2
    withBorrow(addr slot, view):
      doAssert read[seq[seq[Cell]]](view).len == 2
    clear(slot)

const lockedMsg =
  "the array is in use, for example by a For Each over it; call this after the loop"
const typedMsg = "a typed array cannot hold this value; declare the variable As Variant"

block replaceRejected:
  var slot: VARIANT
  write[seq[string]](addr slot, @["keep", "me"])
  keeps(slot, "build before swap"):
    let msg = caughtBlock:
      replace[seq[string]](addr slot, @["ok", "a\xFF"])
    doAssert msg == "row 1, column 2 holds text that is not valid UTF-8", msg
  doAssert roundOwned(@["keep", "me"]) == @["keep", "me"]
  clear(slot)

  var owned: VARIANT
  write[seq[float64]](addr owned, @[1.25, 2.5, 3.75])
  var byref: VARIANT
  byref.vt = VT_BYREF or VT_ARRAY or VT_R8
  byref.pparray = addr owned.parray
  keeps(byref, "typed mismatch"):
    let msg = caughtBlock:
      replace[seq[string]](addr byref, @["no"])
    doAssert msg == typedMsg, msg
  doAssert doublesOf(owned.parray, 3) == @[1.25, 2.5, 3.75]

  inc owned.parray.cLocks
  keeps(byref, "locked array"):
    let msg = caughtBlock:
      replace[seq[float64]](addr byref, @[9.0])
    doAssert msg == lockedMsg, msg
  dec owned.parray.cLocks
  doAssert owned.parray.cLocks == 0
  clear(owned)

const fixedMsg =
  "a fixed-size array cannot be replaced; declare it without bounds or As Variant"

block replaceFixed:
  # VBA frees a fixed-size, static, embedded or automatic array itself, so
  # replace must refuse it untouched on the typed path and the Variant path.
  for flag in [FADF_FIXEDSIZE, FADF_STATIC, FADF_EMBEDDED, FADF_AUTO]:
    var owned: VARIANT
    write[seq[float64]](addr owned, @[1.0, 2.0, 3.0])
    let features = owned.parray.fFeatures
    owned.parray.fFeatures = features or USHORT(flag)
    var byref: VARIANT
    byref.vt = VT_BYREF or VT_ARRAY or VT_R8
    byref.pparray = addr owned.parray
    keeps(byref, "fixed typed array"):
      let msg = refusal("fixed typed array"):
        replace[seq[float64]](addr byref, @[9.0])
      doAssert msg == fixedMsg, msg
    keeps(owned, "fixed array in a Variant"):
      let msg = refusal("fixed array in a Variant"):
        replace[seq[float64]](addr owned, @[9.0])
      doAssert msg == fixedMsg, msg
    var outer = boxed(owned)
    keeps(owned, "fixed array in a Variant by reference"):
      let msg = refusal("fixed array in a Variant by reference"):
        replace[string](addr outer, "text")
      doAssert msg == fixedMsg, msg
    doAssert doublesOf(owned.parray, 3) == @[1.0, 2.0, 3.0]
    owned.parray.fFeatures = features
    clear(owned)

block replaceNeverDimensioned:
  # `Dim a() As Double` never dimensioned passes a null array pointer: it
  # takes an array of its own element type and refuses any other.
  var never: ptr SAFEARRAY = nil
  var byref: VARIANT
  byref.vt = VT_BYREF or VT_ARRAY or VT_R8
  byref.pparray = addr never
  keeps(byref, "never dimensioned, other type"):
    let msg = refusal("never dimensioned, other type"):
      replace[seq[string]](addr byref, @["no"])
    doAssert msg == typedMsg, msg
  doAssert never == nil
  replace[seq[seq[int32]]](addr byref, @[@[1'i32, 2'i32], @[3'i32, 4'i32]])
  doAssert never != nil
  doAssert int(SafeArrayGetDim(never)) == 2
  doAssert doublesOf(never, 4) == @[1.0, 3.0, 2.0, 4.0]
  doAssert SafeArrayDestroy(never) == 0

block replaceAfterBorrow:
  # The stub order: read a copy inside withBorrow, change it, replace after
  # the block. Inside the block our own lock refuses the swap untouched.
  var owned: VARIANT
  write[seq[float64]](addr owned, @[1.0, 2.0])
  var byref: VARIANT
  byref.vt = VT_BYREF or VT_ARRAY or VT_R8
  byref.pparray = addr owned.parray
  var list: seq[float64] = @[]
  withBorrow(addr byref, view):
    list = read[seq[float64]](view)
    keeps(byref, "list replaced inside its block"):
      let msg = refusal("list replaced inside its block"):
        replace[seq[float64]](addr byref, list)
      doAssert msg == lockedMsg, msg
  list.add 3.0
  replace[seq[float64]](addr byref, list)
  doAssert doublesOf(owned.parray, 3) == @[1.0, 2.0, 3.0]
  doAssert owned.parray.cLocks == 0
  clear(owned)

  var slot: VARIANT
  write[seq[seq[Cell]]](
    addr slot,
    @[@[Cell(kind: ckNumber, number: 1.0)], @[Cell(kind: ckString, text: "b")]],
  )
  var table: seq[seq[Cell]] = @[]
  withBorrow(addr slot, view):
    table = read[seq[seq[Cell]]](view)
    keeps(slot, "table replaced inside its block"):
      let msg = refusal("table replaced inside its block"):
        replace[seq[seq[Cell]]](addr slot, table)
      doAssert msg == lockedMsg, msg
  table.add @[Cell(kind: ckBoolean, boolean: true)]
  replace[seq[seq[Cell]]](addr slot, table)
  doAssert axis(slot.parray, 1) == (lo: 1, hi: 3)
  withBorrow(addr slot, view):
    doAssert sameCell(cellAt(view, 1, 0), Cell(kind: ckString, text: "b"))
    doAssert sameCell(cellAt(view, 2, 0), Cell(kind: ckBoolean, boolean: true))
  clear(slot)

  var inner: VARIANT
  inner.vt = VT_R8
  inner.dblVal = 2.5
  var outer = boxed(inner)
  var cell = Cell(kind: ckEmpty)
  withBorrow(addr outer, view):
    cell = read[Cell](view)
  cell = Cell(kind: ckString, text: $(cell.number * 2))
  replace[Cell](addr outer, cell)
  doAssert inner.vt == VT_BSTR
  withBorrow(addr outer, view):
    doAssert textAt(view, 0, 0) == "5.0"
  clear(inner)

proc privateBytes(): int =
  # The commit charge is the process's private bytes. Wine leaves the
  # PrivateUsage field of the extended counters at 0, so it is not used.
  var counters = PROCESS_MEMORY_COUNTERS(cb: DWORD(sizeof(PROCESS_MEMORY_COUNTERS)))
  doAssert GetProcessMemoryInfo(GetCurrentProcess(), addr counters, counters.cb) != 0,
    "memory info"
  int(counters.PagefileUsage)

block replaceFreesOld:
  # Each replace frees the caller's old 8 MB array; keeping it would add
  # 320 MB over 40 calls. Checked on the Variant and the typed by-reference path.
  const mb = 1 shl 20
  var big = newSeq[seq[float64]](1000)
  for r in 0 ..< big.len:
    big[r] = newSeq[float64](1000)
  for byRef in [false, true]:
    var slot: VARIANT
    write[seq[seq[float64]]](addr slot, big)
    var typed: VARIANT
    typed.vt = VT_BYREF or VT_ARRAY or VT_R8
    typed.pparray = addr slot.parray
    let target =
      if byRef:
        addr typed
      else:
        addr slot
    for _ in 1 .. 4:
      replace[seq[seq[float64]]](target, big)
    let before = privateBytes()
    for _ in 1 .. 40:
      replace[seq[seq[float64]]](target, big)
    let grown = privateBytes() - before
    doAssert grown < 16 * mb,
      (if byRef: "by reference" else: "Variant") & " grew " & $(grown div mb) &
        " MB over 40 replaces"
    clear(slot)

block measureReplace:
  var table = newSeq[seq[float64]](200_000)
  for r in 0 ..< table.len:
    table[r] = newSeq[float64](96)
  var slot: VARIANT
  write[seq[seq[float64]]](addr slot, table)
  table[0][0] = 1.0
  let started = getMonoTime()
  replace[seq[seq[float64]]](addr slot, table)
  echo "200000x96 Double() replace, ", mode, " build: ", seconds(started), " seconds"
  doAssert elemTag(slot) == VT_R8
  doAssert doublesOf(slot.parray, 1) == @[1.0]
  clear(slot)

block intElements:
  # `int` is in the closed list: before it was, `write[seq[int]]` did not compile.
  var slot: VARIANT
  write[int](addr slot, high(int))
  doAssert slot.vt == VT_I8 and slot.llVal == high(int64)
  clear(slot)
  write[seq[int]](addr slot, @[1, -2])
  doAssert elemTag(slot) == VT_R8
  doAssert doublesOf(slot.parray, 2) == @[1.0, -2.0]
  clear(slot)
  keeps(slot, "inexact int"):
    let msg = refusal("inexact int"):
      write[seq[seq[int]]](addr slot, @[@[1], @[int(9007199254740993'i64)]])
    doAssert msg == "row 2, column 1 holds an integer a double cannot store exactly",
      msg

block prepareThenCommit:
  # Two write-back parameters: both are built and checked before either is swapped in, so
  # a refusal of the second leaves the first as it was. Before `prepare` existed, `replace`
  # swapped the first before the second was built.
  var first: VARIANT
  write[seq[float64]](addr first, @[1.0, 2.0])
  var owned: VARIANT
  write[seq[float64]](addr owned, @[5.0])
  var second: VARIANT
  second.vt = VT_BYREF or VT_ARRAY or VT_R8
  second.pparray = addr owned.parray
  keeps(first, "first untouched"):
    keeps(second, "second untouched"):
      let msg = caughtBlock:
        var a = prepare[seq[float64]](addr first, @[7.0])
        var b = prepare[seq[string]](addr second, @["no"])
        commit(a)
        commit(b)
      doAssert msg == typedMsg, msg
  var a = prepare[seq[float64]](addr first, @[7.0])
  var b = prepare[seq[float64]](addr second, @[8.0, 9.0])
  doAssert doublesOf(first.parray, 2) == @[1.0, 2.0], "prepare changes nothing"
  commit(a)
  commit(b)
  doAssert doublesOf(first.parray, 1) == @[7.0]
  doAssert doublesOf(owned.parray, 2) == @[8.0, 9.0]
  let again = caughtBlock:
    commit(a)
  doAssert again == "the replacement was already committed", again
  # An Empty cell is a value like any other.
  var e = prepare[Cell](addr first, emptyCell())
  commit(e)
  doAssert first.vt == VT_EMPTY
  # The same variable prepared twice: the second commit finds what the first put there.
  var x = prepare[seq[float64]](addr second, @[1.0])
  var y = prepare[seq[float64]](addr second, @[2.0])
  commit(x)
  commit(y)
  doAssert doublesOf(owned.parray, 1) == @[2.0]
  # A variable whose declared element type changed after `prepare` no longer fits: `commit`
  # compares the declared type with the prepared value's and swaps nothing in.
  var z = prepare[seq[float64]](addr second, @[3.0])
  second.vt = VT_BYREF or VT_ARRAY or VT_BSTR
  keeps(second, "declared type changed"):
    let msg = caughtBlock:
      commit(z)
    doAssert msg == typedMsg, msg
  second.vt = VT_BYREF or VT_ARRAY or VT_R8
  clear(owned)
  # `prepare` reads the element type through Windows: an array whose contents contradict
  # the variable's declared type is refused there.
  var texts: VARIANT
  write[seq[string]](addr texts, @["a"])
  var mislabelled: VARIANT
  mislabelled.vt = VT_BYREF or VT_ARRAY or VT_R8
  mislabelled.pparray = addr texts.parray
  keeps(mislabelled, "contents contradict the declared type"):
    let msg = caughtBlock:
      discard prepare[seq[float64]](addr mislabelled, @[1.0])
    doAssert msg == "the worksheet array type does not match its contents", msg
  clear(texts)
