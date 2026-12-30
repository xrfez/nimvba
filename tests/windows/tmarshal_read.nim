## Under Wine: reads borrowed Variants through oleaut32. Skipping by-reference
## resolution, leaving an array locked, or treating Empty as a number hides a
## broken reader. A bad cell read as a Cell named no expected value ("holds a
## Decimal") before cellAt said what a cell may hold (`named cells`).
## A descriptor with no data is refused by whichever of the borrow's checks the
## OLE implementation reaches first (`noData`). Saw fail first: `cbElements = 0`
## made the old exact lock-message check fail with "returned: the worksheet array
## element size is wrong".
## Saw fail first when the location formatter always used array coordinates.
## The Boolean read of a by-reference scalar failed its "the value" assertion.
## Saw fail first when the one-byte UTF-8 range included U+0080.
## Saw fail first when the #N/A check compared the Cell code with the VBA CVErr number.
## Subtracting the bounds in `extremeEmptyBounds` reports 4,294,967,296 elements
## on each axis whose zero count has LONG's minimum lower bound.
import std/[assertions, monotimes, strutils, times]
import winim/inc/[objbase, windef, winerror]
import nimvba/[cell, marshal]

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

proc borrowFails(src: ptr VARIANT): string =
  caughtBlock:
    withBorrow(src, view):
      discard

proc clear(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear owned value"

proc rectangle(rows, cols, rowLo, colLo: LONG): VARIANT =
  var bounds = [
    SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: rowLo),
    SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: colLo),
  ]
  result.vt = VT_ARRAY or VT_VARIANT
  result.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert result.parray != nil, "rectangle setup"

proc vector(n, lo: LONG, kind: VARTYPE = VT_VARIANT): VARIANT =
  var bounds = [SAFEARRAYBOUND(cElements: ULONG(n), lLbound: lo)]
  result.vt = VT_ARRAY or kind
  result.parray = SafeArrayCreate(kind, 1, addr bounds[0])
  doAssert result.parray != nil, "vector setup"

proc at(v: VARIANT, row, col: LONG): ptr VARIANT =
  var indices = [row, col]
  var data: pointer
  doAssert SafeArrayPtrOfIndex(v.parray, addr indices[0], addr data) == 0,
    "indexed cell"
  result = cast[ptr VARIANT](data)

proc at1(v: VARIANT, index: LONG): ptr VARIANT =
  var indices = [index]
  var data: pointer
  doAssert SafeArrayPtrOfIndex(v.parray, addr indices[0], addr data) == 0,
    "indexed cell"
  result = cast[ptr VARIANT](data)

proc putNumber(v: VARIANT, row, col: LONG, number: float64) =
  let slot = at(v, row, col)
  slot[].vt = VT_R8
  slot[].dblVal = number

proc put1(v: VARIANT, index: LONG, number: float64) =
  let slot = at1(v, index)
  slot[].vt = VT_R8
  slot[].dblVal = number

proc indexedDouble(sa: ptr SAFEARRAY, index: LONG): float64 =
  var indices = [index]
  var data: pointer
  doAssert SafeArrayPtrOfIndex(sa, addr indices[0], addr data) == 0, "indexed double"
  cast[ptr float64](data)[]

proc indexedGrid(sa: ptr SAFEARRAY, row, col: LONG): float64 =
  var indices = [row, col]
  var data: pointer
  doAssert SafeArrayPtrOfIndex(sa, addr indices[0], addr data) == 0, "indexed double"
  cast[ptr float64](data)[]

proc writeDoubles(sa: ptr SAFEARRAY, rows, cols, rowLo, colLo: LONG) =
  for r in 0 ..< rows:
    for c in 0 ..< cols:
      var indices = [rowLo + r, colLo + c]
      var data: pointer
      doAssert SafeArrayPtrOfIndex(sa, addr indices[0], addr data) == 0, "write double"
      cast[ptr float64](data)[] = float64(r * 10 + c)

block missingAndRejected:
  var input: VARIANT
  keeps(input, "nil"):
    doAssert borrowFails(cast[ptr VARIANT](nil)) == "missing worksheet value"
  for tag in [VT_DISPATCH, VT_UNKNOWN]:
    input.vt = VARTYPE(tag)
    keeps(input, "object"):
      doAssert borrowFails(addr input) == "a worksheet value cannot be an object"
  input.vt = VT_UI8
  keeps(input, "unknown tag"):
    doAssert borrowFails(addr input) == "the worksheet value is not a supported type"
  input.vt = VT_BYREF or VT_ARRAY or VT_VARIANT
  keeps(input, "missing array"):
    doAssert borrowFails(addr input) == "missing worksheet array"
  input.vt = VT_BYREF or VT_R8
  keeps(input, "missing byref"):
    doAssert borrowFails(addr input) == "missing worksheet value"
  var bounds = [
    SAFEARRAYBOUND(cElements: 1),
    SAFEARRAYBOUND(cElements: 1),
    SAFEARRAYBOUND(cElements: 1),
  ]
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = SafeArrayCreate(VT_VARIANT, 3, addr bounds[0])
  doAssert input.parray != nil, "3-D setup"
  keeps(input, "3-D"):
    doAssert borrowFails(addr input) == "the worksheet array has 3 dimensions"
  doAssert input.parray.cLocks == 0
  clear(input)
  input = vector(1, 0, VT_DISPATCH)
  keeps(input, "object array"):
    doAssert borrowFails(addr input) == "a worksheet value cannot be an object"
  doAssert input.parray.cLocks == 0
  clear(input)

block scalarByRef:
  var number = 3.5
  var input: VARIANT
  input.vt = VT_BYREF or VT_R8
  input.byref = addr number
  keeps(input, "typed byref"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 3.5, "typed Double by reference"
      doAssert read[float64](view) == 3.5
  doAssert number == 3.5
  var inner: VARIANT
  inner.vt = VT_I4
  inner.lVal = 41
  input.vt = VT_BYREF or VT_VARIANT
  input.pvarVal = addr inner
  keeps(input, "variant byref"):
    withBorrow(addr input, view):
      doAssert read[int32](view) == 41, "Variant by reference"
      let wrongKind = caught(read[bool](view))
      doAssert wrongKind == "the value holds a number, expected a Boolean", wrongKind
      let outside = caught(numberAt(view, 0, 1))
      doAssert outside == "the value is outside the worksheet value", outside
  var mid: VARIANT
  mid.vt = VT_BYREF or VT_R8
  mid.byref = addr number
  input.vt = VT_BYREF or VT_VARIANT
  input.pvarVal = addr mid
  keeps(input, "chained byref"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 3.5, "chained by reference"

block typedArrayByRef:
  var owned = vector(3, 4, VT_R8)
  var data: pointer
  doAssert SafeArrayAccessData(owned.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[float64]](data)
  slots[0] = 1.5
  slots[1] = 2.5
  slots[2] = 4.5
  doAssert SafeArrayUnaccessData(owned.parray) == 0
  doAssert indexedDouble(owned.parray, 4) == 1.5
  var input: VARIANT
  input.vt = VT_BYREF or VT_ARRAY or VT_R8
  input.pparray = addr owned.parray
  keeps(input, "array byref"):
    withBorrow(addr input, view):
      doAssert owned.parray.cLocks == 1, "locked while borrowed"
      doAssert read[seq[float64]](view) == @[1.5, 2.5, 4.5],
        "typed Double() by reference"
      doAssert read[seq[seq[float64]]](view) == @[@[1.5, 2.5, 4.5]]
  doAssert owned.parray.cLocks == 0
  doAssert indexedDouble(owned.parray, 6) == 4.5
  clear(owned)

block locksAndBounds:
  var input = rectangle(2, 3, -2, 7)
  putNumber(input, -2, 7, -3.5)
  putNumber(input, -1, 8, 8)
  keeps(input, "non-one-based"):
    block:
      withBorrow(addr input, outer):
        doAssert input.parray.cLocks == 1
        withBorrow(addr input, inner):
          doAssert input.parray.cLocks == 2, "nested borrow"
          doAssert numberAt(inner, 0, 0) == -3.5
          doAssert numberAt(inner, 1, 1) == 8
        doAssert input.parray.cLocks == 1
    doAssert input.parray.cLocks == 0, "unlocked after the block"
  clear(input)
  input = vector(0, 5, VT_R8)
  keeps(input, "empty typed"):
    withBorrow(addr input, view):
      doAssert read[seq[float64]](view).len == 0
      doAssert read[seq[seq[float64]]](view).len == 0, "empty 1-D is zero rows"
  clear(input)
  input = vector(0, 1)
  keeps(input, "empty variant"):
    withBorrow(addr input, view):
      doAssert read[seq[Cell]](view).len == 0
      doAssert read[seq[seq[string]]](view).len == 0, "empty variant 1-D is zero rows"
  clear(input)

block extremeEmptyBounds:
  const lo = low(LONG)
  var inputs = [vector(0, lo, VT_R8), rectangle(0, 2, lo, 1), rectangle(2, 0, 1, lo)]
  defer:
    for input in inputs.mitems:
      clear(input)
  # Check shape without allocating a list or table if the count wrapped.
  var shapes: array[3, string]
  for i in 0 ..< inputs.len:
    shapes[i] = caught(read[Cell](addr inputs[i]))
  const empty = "expected one value, found none"
  doAssert shapes == [empty, empty, empty], $shapes
  for input in inputs.mitems:
    doAssert read[seq[Cell]](addr input).len == 0
    doAssert input.parray.cLocks == 0
  doAssert read[seq[seq[Cell]]](addr inputs[0]).len == 0
  doAssert read[seq[seq[Cell]]](addr inputs[1]).len == 0
  doAssert read[seq[seq[Cell]]](addr inputs[2]) == @[newSeq[Cell](), newSeq[Cell]()]
  for input in inputs.mitems:
    var output: VARIANT
    mapCells(
      addr input,
      addr output,
      proc(c: Cell): Cell =
        c,
    )
    doAssert read[seq[seq[Cell]]](addr output) == read[seq[seq[Cell]]](addr input)
    doAssert input.parray.cLocks == 0
    clear(output)

block shapes:
  var grid: VARIANT
  var bounds = [
    SAFEARRAYBOUND(cElements: 2, lLbound: -4), SAFEARRAYBOUND(cElements: 3, lLbound: 10)
  ]
  grid.vt = VT_ARRAY or VT_R8
  grid.parray = SafeArrayCreate(VT_R8, 2, addr bounds[0])
  doAssert grid.parray != nil, "typed rectangle"
  writeDoubles(grid.parray, 2, 3, -4, 10)
  keeps(grid, "typed rectangle"):
    withBorrow(addr grid, view):
      let table = read[seq[seq[float64]]](view)
      doAssert table == @[@[0.0, 1.0, 2.0], @[10.0, 11.0, 12.0]]
      doAssert indexedGrid(grid.parray, -4, 10) == table[0][0]
      doAssert indexedGrid(grid.parray, -3, 12) == table[1][2]
      let msg = caught(read[seq[float64]](view))
      doAssert msg == "expected one row or one column, found 2 rows and 3 columns"
      let scalar = caught(read[float64](view))
      doAssert scalar == "expected one value, found 2 rows and 3 columns"
  clear(grid)
  var row = rectangle(1, 3, 2, -1)
  putNumber(row, 2, -1, 4)
  putNumber(row, 2, 0, 5)
  putNumber(row, 2, 1, 6)
  keeps(row, "one row"):
    withBorrow(addr row, view):
      doAssert read[seq[float64]](view) == @[4.0, 5.0, 6.0]
      doAssert read[seq[seq[float64]]](view) == @[@[4.0, 5.0, 6.0]]
  clear(row)
  var col = rectangle(3, 1, 0, 4)
  putNumber(col, 0, 4, 7)
  putNumber(col, 1, 4, 8)
  putNumber(col, 2, 4, 9)
  keeps(col, "one column"):
    withBorrow(addr col, view):
      doAssert read[seq[float64]](view) == @[7.0, 8.0, 9.0]
      doAssert read[seq[seq[float64]]](view) == @[@[7.0], @[8.0], @[9.0]]
  clear(col)
  var lone: VARIANT
  lone.vt = VT_R8
  lone.dblVal = 1.25
  keeps(lone, "scalar shapes"):
    withBorrow(addr lone, view):
      doAssert read[float64](view) == 1.25
      doAssert read[seq[float64]](view) == @[1.25]
      doAssert read[seq[seq[float64]]](view) == @[@[1.25]]
  var line = vector(3, 5)
  put1(line, 5, 1)
  put1(line, 6, 2)
  put1(line, 7, 3)
  keeps(line, "1-D variant"):
    withBorrow(addr line, view):
      doAssert read[seq[float64]](view) == @[1.0, 2.0, 3.0]
      doAssert read[seq[seq[float64]]](view) == @[@[1.0, 2.0, 3.0]]
      doAssert at1(line, 7)[].dblVal == 3
  clear(line)

block readers:
  var input: VARIANT
  input.vt = VT_EMPTY
  keeps(input, "empty number"):
    let msg = caughtBlock:
      withBorrow(addr input, view):
        discard numberAt(view, 0, 0)
    doAssert msg == "the value holds Empty, expected a number", msg
  var units = [0x03bb'u16, 0'u16, 0xD83D'u16, 0xDE00'u16]
  input.vt = VT_BSTR
  input.bstrVal = SysAllocStringLen(addr units[0], UINT(units.len))
  doAssert cast[pointer](input.bstrVal) != nil, "text setup"
  keeps(input, "text number"):
    withBorrow(addr input, view):
      doAssert textAt(view, 0, 0) == "λ\0😀"
      doAssert read[string](view) == "λ\0😀"
      let msg = caught(numberAt(view, 0, 0))
      doAssert msg == "the value holds text, expected a number"
  clear(input)
  input.vt = VT_BSTR
  input.bstrVal = cast[BSTR](nil)
  keeps(input, "nil bstr"):
    withBorrow(addr input, view):
      doAssert textAt(view, 0, 0) == ""
  input.vt = VT_BOOL
  input.boolVal = VARIANT_TRUE
  keeps(input, "bool"):
    withBorrow(addr input, view):
      doAssert boolAt(view, 0, 0) == true
      doAssert read[bool](view) == true
      let msg = caught(numberAt(view, 0, 0))
      doAssert msg == "the value holds a Boolean, expected a number"
      let text = caught(textAt(view, 0, 0))
      doAssert text == "the value holds a Boolean, expected text"
  block:
    withBorrow(addr input, view):
      input.boolVal = 2
      doAssert boolAt(view, 0, 0) == true
      input.boolVal = VARIANT_FALSE
      doAssert boolAt(view, 0, 0) == false
  input.vt = VT_R8
  input.dblVal = 1
  keeps(input, "bool rejects number"):
    withBorrow(addr input, view):
      let msg = caught(boolAt(view, 0, 0))
      doAssert msg == "the value holds a number, expected a Boolean"
  input.vt = VT_ERROR
  input.scode = 0x800A07FA'i32
  keeps(input, "error cell"):
    withBorrow(addr input, view):
      let cell = cellAt(view, 0, 0)
      doAssert cell.kind == ckError and cell.errorCode == errNA,
        "a #N/A Variant must match the worksheet error code in Nim"
      let msg = caught(numberAt(view, 0, 0))
      doAssert msg == "the value holds an error, expected a number"
  var money: CY
  money.Lo = 25000
  money.Hi = 0
  input.vt = VT_CY
  input.cyVal = money
  keeps(input, "currency"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 2.5
      doAssert cellAt(view, 0, 0).number == 2.5
  money.Lo = 15000
  input.cyVal = money
  keeps(input, "fractional currency"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 1.5
      let msg = caught(read[int64](view))
      doAssert msg == "the value holds a number that is not a 64-bit integer"
  input.vt = VT_DATE
  input.date = 1.5
  keeps(input, "date"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 1.5
      doAssert read[float64](view) == 1.5
  input.vt = VT_I8
  input.llVal = 9007199254740993'i64
  keeps(input, "wide integer"):
    withBorrow(addr input, view):
      doAssert read[int64](view) == 9007199254740993'i64
      doAssert numberAt(view, 0, 0) == 9007199254740992.0
  input.vt = VT_UI4
  input.ulVal = -1
  keeps(input, "high unsigned"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 4294967295.0
      doAssert read[int64](view) == 4294967295'i64
      let msg = caught(read[int32](view))
      doAssert msg == "the value holds a number that is not a 32-bit integer"

block integers:
  var input: VARIANT
  input.vt = VT_R8
  input.dblVal = 1.5
  keeps(input, "non-integral"):
    withBorrow(addr input, view):
      let msg = caught(read[int16](view))
      doAssert msg == "the value holds a number that is not a 16-bit integer"
  input.dblVal = NaN
  keeps(input, "nan"):
    withBorrow(addr input, view):
      let msg = caught(read[int32](view))
      doAssert msg == "the value holds a number that is not a 32-bit integer"
  input.dblVal = Inf
  keeps(input, "inf"):
    withBorrow(addr input, view):
      let msg = caught(read[uint8](view))
      doAssert msg == "the value holds a number that is not a byte"
  proc reject(value: int64, kind: string) =
    input.vt = VT_I8
    input.llVal = value
    keeps(input, kind):
      withBorrow(addr input, view):
        let msg = caught(read[int16](view))
        let expected = "the value holds a number that is not a " & kind
        doAssert msg == expected, msg

  reject(32768, "16-bit integer")
  reject(-32769, "16-bit integer")
  input.llVal = 256
  keeps(input, "byte range"):
    withBorrow(addr input, view):
      let msg = caught(read[uint8](view))
      doAssert msg == "the value holds a number that is not a byte"
  input.llVal = -1
  keeps(input, "negative byte"):
    withBorrow(addr input, view):
      let msg = caught(read[uint8](view))
      doAssert msg == "the value holds a number that is not a byte"
  input.llVal = 32767
  keeps(input, "int16 max"):
    withBorrow(addr input, view):
      doAssert read[int16](view) == 32767
  input.llVal = -32768
  keeps(input, "int16 min"):
    withBorrow(addr input, view):
      doAssert read[int16](view) == -32768
  input.llVal = 255
  keeps(input, "byte max"):
    withBorrow(addr input, view):
      doAssert read[uint8](view) == 255
  input.vt = VT_R8
  input.dblVal = 1.0
  keeps(input, "integral float"):
    withBorrow(addr input, view):
      doAssert read[int64](view) == 1
  # Fails with "not a 64-bit integer" when the exactness refusal shares its
  # message with the range refusal.
  input.dblVal = 1152921504606846976.0
  keeps(input, "beyond 2^53"):
    withBorrow(addr input, view):
      let msg = caught(read[int64](view))
      doAssert msg == "the value holds a number too large to convert exactly", msg
      let small = caught(read[int16](view))
      doAssert small == "the value holds a number that is not a 16-bit integer", small
  input.dblVal = -9223372036854775808.0
  keeps(input, "int64 low beyond 2^53"):
    withBorrow(addr input, view):
      let msg = caught(read[int64](view))
      doAssert msg == "the value holds a number too large to convert exactly", msg
  for big in [9223372036854775808.0, Inf]:
    input.dblVal = big
    keeps(input, "beyond int64"):
      withBorrow(addr input, view):
        let msg = caught(read[int64](view))
        doAssert msg == "the value holds a number that is not a 64-bit integer", msg
  for invalid in [NaN, Inf, NegInf, 1e39]:
    input.dblVal = invalid
    keeps(input, "invalid float32"):
      withBorrow(addr input, view):
        let msg = caught(read[float32](view))
        doAssert msg == "the value holds a number that is not a 32-bit number", msg
  input.dblVal = 1.25
  keeps(input, "float32"):
    withBorrow(addr input, view):
      doAssert read[float32](view) == 1.25'f32

block textFailures:
  var unpaired = [uint16('a'), uint16('b'), 0xD800'u16, uint16('c'), 0xDC00'u16]
  var input: VARIANT
  input.vt = VT_BSTR
  input.bstrVal = SysAllocStringLen(addr unpaired[0], UINT(unpaired.len))
  doAssert pointer(input.bstrVal) != nil, "unpaired surrogate setup"
  var decoded = "previous value"
  doAssert decodeUtf16(input.bstrVal, decoded) == 3, "first unpaired surrogate"
  doAssert decoded == "ab", "decoded prefix before the unpaired surrogate"
  keeps(input, "bad utf16"):
    withBorrow(addr input, view):
      let msg = caught(textAt(view, 0, 0))
      doAssert msg == "the value holds text that is not valid Unicode"
      doAssert caught(cellAt(view, 0, 0)) == msg
  clear(input)
  var odd = [byte('A'), 0'u8, byte('B')]
  input.vt = VT_BSTR
  input.bstrVal = SysAllocStringByteLen(cast[LPCSTR](addr odd[0]), UINT(3))
  doAssert cast[pointer](input.bstrVal) != nil, "odd-byte setup"
  keeps(input, "odd byte"):
    withBorrow(addr input, view):
      let msg = caught(textAt(view, 0, 0))
      doAssert msg == "the value holds text with a broken length"
      doAssert caught(cellAt(view, 0, 0)) == msg
  clear(input)

block utf16Boundaries:
  proc checkText(bstr: BSTR, expected: string) =
    var input: VARIANT
    input.vt = VT_BSTR
    input.bstrVal = bstr
    defer:
      clear(input)
    withBorrow(addr input, view):
      doAssert textAt(view, 0, 0) == expected, "UTF-16 text read"
      let cell = cellAt(view, 0, 0)
      doAssert cell.kind == ckString and cell.text == expected, "UTF-16 Cell read"
      doAssert read[seq[string]](view) == @[expected]
      doAssert read[seq[Cell]](view)[0].text == expected
      doAssert read[seq[seq[string]]](view) == @[@[expected]]
      doAssert read[seq[seq[Cell]]](view)[0][0].text == expected

  proc checkUnits(units: openArray[uint16], expected: string) =
    let bstr =
      SysAllocStringLen((if units.len > 0: addr units[0] else: nil), UINT(units.len))
    doAssert pointer(bstr) != nil, "UTF-16 boundary setup"
    checkText(bstr, expected)

  for (unit, expected) in [
    (0x007F'u16, "\x7F"),
    (0x0080'u16, "\xC2\x80"),
    (0x07FF'u16, "\xDF\xBF"),
    (0x0800'u16, "\xE0\xA0\x80"),
    (0xFFFF'u16, "\xEF\xBF\xBF"),
  ]:
    checkUnits([unit], expected)
    checkUnits([uint16('a'), uint16('b'), unit], "ab" & expected)
  checkUnits([uint16('a'), uint16('b'), 0xD83D'u16, 0xDE00'u16], "ab😀")
  checkUnits([uint16('a'), 0'u16, uint16('b')], "a\0b")
  checkUnits([], "")
  checkText(BSTR(nil), "")

block innerRejection:
  var input = rectangle(2, 2, 1, 1)
  at(input, 1, 1)[].vt = VT_DISPATCH
  at(input, 1, 2)[].vt = VT_R8
  at(input, 1, 2)[].dblVal = 4
  keeps(input, "inner object"):
    withBorrow(addr input, view):
      doAssert input.parray.cLocks == 1
      let msg = caught(cellAt(view, 0, 0))
      doAssert msg ==
        "row 1, column 1 holds an object, expected a number, text, a Boolean, " &
        "an error or Empty", msg
      let number = caught(numberAt(view, 0, 0))
      doAssert number == "row 1, column 1 holds an object, expected a number"
      doAssert numberAt(view, 0, 1) == 4
  doAssert input.parray.cLocks == 0
  var nested = vector(1, 0)
  at(input, 2, 1)[].vt = nested.vt
  at(input, 2, 1)[].parray = nested.parray
  nested.vt = VT_EMPTY
  keeps(input, "inner array"):
    withBorrow(addr input, view):
      let msg = caught(cellAt(view, 1, 0))
      doAssert msg == "row 2, column 1 holds an array, expected a cell"
  doAssert input.parray.cLocks == 0
  keeps(input, "outside"):
    withBorrow(addr input, view):
      let msg = caught(cellAt(view, 2, 0))
      doAssert msg == "row 3, column 1 is outside the worksheet value"
  clear(input)

block innerByRef:
  var input = vector(2, -4)
  let slot = at1(input, -3)
  var flag: VARIANT
  flag.vt = VT_BOOL
  flag.boolVal = VARIANT_TRUE
  slot[].vt = VT_BYREF or VT_VARIANT
  slot[].pvarVal = addr flag
  put1(input, -4, 1.0)
  keeps(input, "list with a Variant by reference"):
    withBorrow(addr input, view):
      let msg = caught(read[seq[int32]](view))
      doAssert msg == "row 1, column 2 holds a Boolean, expected a number", msg
  slot[].pvarVal = nil
  keeps(input, "missing Variant reference"):
    withBorrow(addr input, view):
      let msg = caught(textAt(view, 0, 1))
      doAssert msg == "row 1, column 2 is missing", msg
  slot[].vt = VT_BYREF or VT_R8
  keeps(input, "missing number reference"):
    withBorrow(addr input, view):
      let msg = caught(numberAt(view, 0, 1))
      doAssert msg == "row 1, column 2 is missing", msg
  slot[].vt = VT_BYREF or VT_ARRAY or VT_VARIANT
  keeps(input, "missing array reference inside a cell"):
    withBorrow(addr input, view):
      let msg = caught(cellAt(view, 0, 1))
      doAssert msg == "row 1, column 2 holds an array, expected a cell", msg
  var chain: array[8, VARIANT]
  for i in 0 ..< chain.len:
    chain[i].vt = VT_BYREF or VT_VARIANT
    chain[i].pvarVal =
      if i == 0:
        addr flag
      else:
        addr chain[i - 1]
  slot[].vt = VT_BYREF or VT_VARIANT
  slot[].pvarVal = addr chain[^1]
  keeps(input, "nine Variant references"):
    withBorrow(addr input, view):
      let msg = caught(boolAt(view, 0, 1))
      doAssert msg == "row 1, column 2 is missing", msg
  clear(input)

block typedElements:
  var input = vector(2, 0, VT_I2)
  var data: pointer
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[int16]](data)[0] = 11
  cast[ptr UncheckedArray[int16]](data)[1] = -4
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "i2"):
    withBorrow(addr input, view):
      doAssert read[seq[int16]](view) == @[11'i16, -4'i16]
  clear(input)
  input = vector(1, 0, VT_UI1)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[uint8]](data)[0] = 255
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "ui1"):
    withBorrow(addr input, view):
      doAssert read[seq[uint8]](view) == @[255'u8]
  clear(input)
  input = vector(1, 0, VT_BOOL)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[int16]](data)[0] = VARIANT_TRUE
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "bool array"):
    withBorrow(addr input, view):
      doAssert read[seq[bool]](view) == @[true]
  clear(input)
  input = vector(1, 0, VT_I4)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[int32]](data)[0] = -2000000
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "i4"):
    withBorrow(addr input, view):
      doAssert read[seq[int32]](view) == @[-2000000'i32]
  clear(input)
  input = vector(1, 0, VT_I8)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[int64]](data)[0] = 9007199254740993'i64
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "i8 array"):
    withBorrow(addr input, view):
      doAssert read[seq[int64]](view) == @[9007199254740993'i64]
  clear(input)
  input = vector(1, 0, VT_R4)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[float32]](data)[0] = 0.125'f32
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "r4"):
    withBorrow(addr input, view):
      doAssert read[seq[float32]](view) == @[0.125'f32]
  clear(input)
  input = vector(1, 0, VT_DATE)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[float64]](data)[0] = 3.25
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "date array"):
    withBorrow(addr input, view):
      doAssert read[seq[float64]](view) == @[3.25]
  clear(input)
  input = vector(1, 0, VT_CY)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[int64]](data)[0] = 20000
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "cy array"):
    withBorrow(addr input, view):
      doAssert numberAt(view, 0, 0) == 2.0
  clear(input)
  var text = [0x0041'u16, 0'u16, 0x0042'u16]
  input = vector(1, 0, VT_BSTR)
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  cast[ptr UncheckedArray[BSTR]](data)[0] =
    SysAllocStringLen(addr text[0], UINT(text.len))
  doAssert SafeArrayUnaccessData(input.parray) == 0
  keeps(input, "bstr array"):
    withBorrow(addr input, view):
      doAssert read[seq[string]](view) == @["A\0B"]
  clear(input)
  input = vector(1, 0, VT_I2)
  let saved = input.parray.cbElements
  input.parray.cbElements = 4
  let msg = borrowFails(addr input)
  doAssert msg == "the worksheet array element size is wrong", msg
  input.parray.cbElements = saved
  doAssert input.parray.cLocks == 0
  clear(input)

block strictFallback:
  # Fails when the Variant fast path in readTable reads a non-Double cell as
  # 0.0 instead of calling numberAt (seen with numberAt replaced by 0.0).
  # A typed Double() array cannot hold text or Empty, so its fast path has
  # no such cell to refuse.
  var bstr = 0x0041'u16
  for (vt, kind) in [(VT_BSTR, "text"), (VT_EMPTY, "Empty")]:
    var grid = rectangle(3, 2, 1, 1)
    for r in 1 .. 3:
      for c in 1 .. 2:
        putNumber(grid, LONG(r), LONG(c), float64(r * 10 + c))
    let odd = at(grid, 2, 1)
    odd[].vt = VARTYPE(vt)
    if vt == VT_BSTR:
      odd[].bstrVal = SysAllocStringLen(addr bstr, UINT(1))
    keeps(grid, kind & " in a table"):
      withBorrow(addr grid, view):
        let msg = caught(read[seq[seq[float64]]](view))
        doAssert msg == "row 2, column 1 holds " & kind & ", expected a number", msg
    clear(grid)
    var column = rectangle(3, 1, 1, 1)
    for r in 1 .. 3:
      putNumber(column, LONG(r), 1, float64(r))
    let low = at(column, 3, 1)
    low[].vt = VARTYPE(vt)
    if vt == VT_BSTR:
      low[].bstrVal = SysAllocStringLen(addr bstr, UINT(1))
    keeps(column, kind & " in a column"):
      withBorrow(addr column, view):
        let msg = caught(read[seq[float64]](view))
        doAssert msg == "row 3, column 1 holds " & kind & ", expected a number", msg
        let table = caught(read[seq[seq[float64]]](view))
        doAssert table == "row 3, column 1 holds " & kind & ", expected a number", table
    clear(column)
    var line = vector(3, 0)
    for i in 0 .. 2:
      put1(line, LONG(i), float64(i))
    let mid = at1(line, 1)
    mid[].vt = VARTYPE(vt)
    if vt == VT_BSTR:
      mid[].bstrVal = SysAllocStringLen(addr bstr, UINT(1))
    keeps(line, kind & " in a 1-D array"):
      withBorrow(addr line, view):
        let msg = caught(read[seq[float64]](view))
        doAssert msg == "row 1, column 2 holds " & kind & ", expected a number", msg
        let table = caught(read[seq[seq[float64]]](view))
        doAssert table == "row 1, column 2 holds " & kind & ", expected a number", table
    clear(line)

block readingOrder:
  # Fails when a table is read columns outer: the first refused cell is then
  # row 2, column 1 instead of row 1, column 2.
  var grid = rectangle(2, 2, 1, 1)
  putNumber(grid, 1, 1, 1)
  putNumber(grid, 2, 2, 4)
  keeps(grid, "reading order"):
    withBorrow(addr grid, view):
      let msg = caught(read[seq[seq[float64]]](view))
      doAssert msg == "row 1, column 2 holds Empty, expected a number", msg
      let integers = caught(read[seq[seq[int32]]](view))
      doAssert integers == "row 1, column 2 holds Empty, expected a number", integers
  clear(grid)

block namedKinds:
  # Fails when Null and Decimal are refused as "not a supported type" or "an
  # unsupported value", or a missing argument reads as an error cell (kindName,
  # acceptScalar and cellAt without their cases).
  var input: VARIANT
  for (tag, kind) in [(VT_NULL, "Null"), (VT_DECIMAL, "a Decimal")]:
    input.vt = VARTYPE(tag)
    keeps(input, kind):
      withBorrow(addr input, view):
        let number = caught(read[float64](view))
        doAssert number == "the value holds " & kind & ", expected a number", number
        let text = caught(textAt(view, 0, 0))
        doAssert text == "the value holds " & kind & ", expected text", text
        let cell = caught(read[Cell](view))
        doAssert cell ==
          "the value holds " & kind & ", expected a number, text, a Boolean, " &
          "an error or Empty", cell
  input.vt = VT_ERROR
  input.scode = DISP_E_PARAMNOTFOUND
  keeps(input, "missing argument"):
    doAssert borrowFails(addr input) == "the argument is missing"
  var code = DISP_E_PARAMNOTFOUND
  var outer: VARIANT
  outer.vt = VT_BYREF or VT_ERROR
  outer.byref = addr code
  keeps(outer, "missing argument by reference"):
    doAssert borrowFails(addr outer) == "the argument is missing"
  var grid = rectangle(2, 2, 1, 1)
  putNumber(grid, 1, 1, 1)
  at(grid, 1, 2)[].vt = VT_NULL
  at(grid, 2, 1)[].vt = VT_ERROR
  at(grid, 2, 1)[].scode = DISP_E_PARAMNOTFOUND
  at(grid, 2, 2)[].vt = VT_DECIMAL
  keeps(grid, "named cells"):
    withBorrow(addr grid, view):
      let null = caught(read[seq[seq[float64]]](view))
      doAssert null == "row 1, column 2 holds Null, expected a number", null
      let missing = caught(numberAt(view, 1, 0))
      doAssert missing == "row 2, column 1 holds a missing argument, expected a number",
        missing
      let missingCell = caught(cellAt(view, 1, 0))
      doAssert missingCell ==
        "row 2, column 1 holds a missing argument, expected a number, " &
        "text, a Boolean, an error or Empty", missingCell
      let decimal = caught(numberAt(view, 1, 1))
      doAssert decimal == "row 2, column 2 holds a Decimal, expected a number", decimal
      let cell = caught(cellAt(view, 1, 1))
      doAssert cell ==
        "row 2, column 2 holds a Decimal, expected a number, text, a Boolean, " &
        "an error or Empty", cell
      let flag = caught(boolAt(view, 0, 1))
      doAssert flag == "row 1, column 2 holds Null, expected a Boolean", flag
  clear(grid)

block oneByOne:
  # Fails when readScalar refuses any array: "expected one value, found 1 rows
  # and 1 columns".
  var grid = rectangle(1, 1, 1, 1)
  putNumber(grid, 1, 1, 2.5)
  keeps(grid, "1 x 1 Variant"):
    withBorrow(addr grid, view):
      doAssert read[float64](view) == 2.5
      doAssert read[seq[seq[float64]]](view) == @[@[2.5]]
      doAssert read[Cell](view).number == 2.5
      doAssert read[seq[float64]](view) == @[2.5]
  clear(grid)
  var line = vector(1, 7, VT_R8)
  var data: pointer
  doAssert SafeArrayAccessData(line.parray, addr data) == 0
  cast[ptr UncheckedArray[float64]](data)[0] = 4.0
  doAssert SafeArrayUnaccessData(line.parray) == 0
  keeps(line, "one typed element"):
    withBorrow(addr line, view):
      doAssert read[float64](view) == 4.0
      doAssert read[int16](view) == 4'i16
  clear(line)
  var row = rectangle(1, 3, 1, 1)
  keeps(row, "one row is not one value"):
    withBorrow(addr row, view):
      let msg = caught(read[float64](view))
      doAssert msg == "expected one value, found 1 row and 3 columns", msg
  clear(row)
  var column = rectangle(2, 1, 1, 1)
  keeps(column, "one column is not one value"):
    withBorrow(addr column, view):
      let msg = caught(read[float64](view))
      doAssert msg == "expected one value, found 2 rows and 1 column", msg
  clear(column)
  var empty = vector(0, 0, VT_R8)
  keeps(empty, "no elements is not one value"):
    withBorrow(addr empty, view):
      doAssert caught(read[float64](view)) == "expected one value, found none"
  clear(empty)

block unallocated:
  # Fails when a never-dimensioned array (null descriptor) raises "missing
  # worksheet array" instead of reading as no elements.
  var none: ptr SAFEARRAY = nil
  for tag in [VARTYPE(VT_R8), VARTYPE(VT_VARIANT)]:
    var input: VARIANT
    input.vt = VT_BYREF or VT_ARRAY or tag
    input.pparray = addr none
    keeps(input, "unallocated by reference"):
      withBorrow(addr input, view):
        doAssert read[seq[float64]](view).len == 0
        doAssert read[seq[seq[float64]]](view).len == 0, "a table of zero rows"
        doAssert read[seq[Cell]](view).len == 0
        doAssert read[seq[seq[string]]](view).len == 0
        doAssert caught(read[float64](view)) == "expected one value, found none"
        doAssert caught(numberAt(view, 0, 0)) ==
          "row 1, column 1 is outside the worksheet value"
    input.vt = VT_ARRAY or tag
    input.parray = nil
    keeps(input, "unallocated in a Variant"):
      withBorrow(addr input, view):
        doAssert read[seq[int32]](view).len == 0
        doAssert read[seq[seq[float64]]](view).len == 0
  var objects: VARIANT
  objects.vt = VT_BYREF or VT_ARRAY or VT_DISPATCH
  objects.pparray = addr none
  keeps(objects, "unallocated objects"):
    doAssert borrowFails(addr objects) == "a worksheet value cannot be an object"

block leavesUnlocked:
  # Fails when withBorrow unlocks after its body without try/finally: a raise
  # or a return inside the block leaves the array locked.
  var input = rectangle(1, 2, 1, 1)
  putNumber(input, 1, 1, 3)
  keeps(input, "raise inside"):
    let msg = caughtBlock:
      withBorrow(addr input, view):
        doAssert input.parray.cLocks == 1
        discard textAt(view, 0, 0)
    doAssert msg == "row 1, column 1 holds a number, expected text", msg
    doAssert input.parray.cLocks == 0
  proc first(v: var VARIANT): float64 =
    withBorrow(addr v, view):
      return numberAt(view, 0, 0)

  keeps(input, "return inside"):
    doAssert first(input) == 3
    doAssert input.parray.cLocks == 0
  clear(input)

block breakLeavesLoop:
  # Fails when withBorrow's block captures break: the body then runs 6 times
  # and the caller's loop does not stop.
  var input = vector(1, 0, VT_R8)
  var visits = 0
  for i in 0 ..< 6:
    withBorrow(addr input, view):
      inc visits
      if i == 1:
        break
  doAssert visits == 2, "break visited " & $visits & ", not 2"
  doAssert input.parray.cLocks == 0, "locked after break"
  clear(input)

block readPointer:
  # Fails when stubs cannot read through read[T](src), or when a rejection
  # leaves the array locked.
  var number = 1.25
  var scalar: VARIANT
  scalar.vt = VT_BYREF or VT_R8
  scalar.byref = addr number
  doAssert read[float64](addr scalar) == 1.25
  var cellIn: VARIANT
  cellIn.vt = VT_R8
  cellIn.dblVal = 7.5
  let cell = read[Cell](addr cellIn)
  doAssert cell.kind == ckNumber and cell.number == 7.5
  var line = vector(3, 1)
  put1(line, 1, 1.0)
  put1(line, 2, 2.0)
  put1(line, 3, 3.0)
  keeps(line, "list through the pointer"):
    doAssert read[seq[float64]](addr line) == @[1.0, 2.0, 3.0]
    doAssert line.parray.cLocks == 0
    let msg = caught(read[float64](addr line))
    doAssert msg == "expected one value, found 1 row and 3 columns", msg
    doAssert line.parray.cLocks == 0, "locked after a rejection"
  clear(line)
  var grid = rectangle(2, 2, 1, 1)
  putNumber(grid, 1, 1, 1.0)
  putNumber(grid, 1, 2, 2.0)
  putNumber(grid, 2, 1, 3.0)
  putNumber(grid, 2, 2, 4.0)
  keeps(grid, "table through the pointer"):
    doAssert read[seq[seq[float64]]](addr grid) == @[@[1.0, 2.0], @[3.0, 4.0]]
    doAssert grid.parray.cLocks == 0
  clear(grid)

proc borrowRefusal(msg: string): bool =
  const fixed = [
    "the worksheet array type does not match its contents",
    "the worksheet array element size is wrong", "the worksheet array is too large",
    "the worksheet array could not be locked",
  ]
  const head = "the worksheet array has "
  const tail = " dimensions"
  msg in fixed or (
    msg.len > head.len + tail.len and msg.startsWith(head) and msg.endsWith(tail) and
    msg[head.len ..< msg.len - tail.len].allCharsInSet(Digits)
  )

block noData:
  # A descriptor with no data is refused and left unlocked and unchanged. Which
  # of the borrow's checks fires first depends on the OLE implementation. Prints
  # the message. `keeps` requires the descriptor unchanged.
  var sa: ptr SAFEARRAY
  doAssert SafeArrayAllocDescriptorEx(VT_R8, 1, addr sa) == 0, "descriptor"
  sa.rgsabound[0] = SAFEARRAYBOUND(cElements: 2, lLbound: 0)
  doAssert sa.pvData == nil
  var input: VARIANT
  input.vt = VT_ARRAY or VT_R8
  input.parray = sa
  keeps(input, "no data"):
    let returned = borrowFails(addr input)
    echo "noData returned: ", returned
    doAssert borrowRefusal(returned), "returned: " & returned
    doAssert sa.cLocks == 0, "locks left: " & $sa.cLocks
  doAssert SafeArrayDestroyDescriptor(sa) == 0

block wideGrid:
  const rows = 200_000
  const cols = 96
  var bounds = [
    SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: 1),
    SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1),
  ]
  var input: VARIANT
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert input.parray != nil, "wide grid"
  var data: pointer
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[VARIANT]](data)
  for c in 0 ..< cols:
    let base = c * rows
    for r in 0 ..< rows:
      slots[base + r].vt = VT_R8
      slots[base + r].dblVal = float64(r * 100 + c)
  doAssert SafeArrayUnaccessData(input.parray) == 0
  proc sample(row, col: LONG): float64 =
    var indices = [row, col]
    var slot: pointer
    doAssert SafeArrayPtrOfIndex(input.parray, addr indices[0], addr slot) == 0
    let cell = cast[ptr VARIANT](slot)
    doAssert cell[].vt == VT_R8
    cell[].dblVal

  doAssert sample(1, 1) == 0
  doAssert sample(2, 3) == 102
  doAssert sample(LONG(rows), LONG(cols)) == float64((rows - 1) * 100 + (cols - 1))
  let locks = input.parray.cLocks
  const mode =
    when defined(danger):
      "danger"
    elif defined(release):
      "release"
    else:
      "debug"
  let started = getMonoTime()
  block:
    withBorrow(addr input, view):
      let table = read[seq[seq[float64]]](view)
      let seconds = (getMonoTime() - started).inNanoseconds.float64 / 1e9
      echo "200000x96 Variant read, ", mode, " build: ", seconds, " seconds"
      doAssert table[0][0] == sample(1, 1)
      doAssert table[1][2] == sample(2, 3)
      doAssert table[rows - 1][cols - 1] == sample(LONG(rows), LONG(cols))
  doAssert input.parray.cLocks == locks
  doAssert sample(2, 3) == 102
  clear(input)

block intTargets:
  # `int` is in the closed list: before it was, `read[seq[int]]` did not compile.
  var input = vector(3, 1)
  put1(input, 1, 4.0)
  put1(input, 2, -7.0)
  put1(input, 3, 9007199254740992.0)
  keeps(input, "int list"):
    withBorrow(addr input, view):
      doAssert read[seq[int]](view) == @[4, -7, 9007199254740992]
      doAssert read[seq[seq[int]]](view) == @[@[4, -7, 9007199254740992]]
  put1(input, 2, 1.5)
  keeps(input, "int refused"):
    withBorrow(addr input, view):
      let msg = caught(read[seq[int]](view))
      doAssert msg == "row 1, column 2 holds a number that is not a 64-bit integer", msg
  clear(input)
  var one: VARIANT
  one.vt = VT_I4
  one.lVal = 12
  doAssert read[int](addr one) == 12
