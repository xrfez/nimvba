## Under Wine: writes a result into an empty Variant and replaces a caller's
## value only after the replacement is built. Skipping cleanup after a failed
## write, swapping before the build, or writing number arrays as Variants
## hides a broken writer.

import std/[times, assertions]
import winim/inc/[objbase, windef]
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

proc clear(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear owned value"

proc sameCell(got, want: Cell): bool =
  if got.kind != want.kind:
    return false
  case want.kind
  of ckEmpty: true
  of ckNumber: got.number == want.number
  of ckBoolean: got.boolean == want.boolean
  of ckString: got.text == want.text
  of ckError: got.errorCode == want.errorCode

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
  let code = 0x800A07DF'i32
  write[Cell](addr slot, errorCell(code))
  doAssert slot.vt == VT_ERROR, "error tag"
  doAssert slot.scode == code, "error code exact"
  doAssert sameCell(roundScalar(errorCell(code)), errorCell(code))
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
