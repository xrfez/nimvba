## Under Wine: calls the Windows Automation API (oleaut32) through winim
## Returning Empty breaks the numeric callback check. Skipping tag or descriptor checks,
## accepting odd-byte BSTRs, ignoring text conversion failures, or omitting array unlock breaks
## the rejection cases.
import std/assertions
import winim/inc/[objbase, windef]
import nimvba/[cell, worksheet]
from worksheetfailures import checkAutomationFailures

proc twice(cell: Cell): Cell {.raises: [].} =
  if cell.kind == ckNumber: numberCell(2 * cell.number) else: cell

block scalarNumber:
  var input: VARIANT
  input.vt = VT_R8
  input.dblVal = 1.25
  let output = mapWorksheetCells(addr input, twice)
  doAssert output.vt == VT_R8 and output.dblVal == 2.5, "numeric callback"
  doAssert input.vt == VT_R8 and input.dblVal == 1.25

const
  ArrayTag = VT_ARRAY or VT_VARIANT
  NativeValueError = -2146826273'i32
  TextUnits = [0x03bb'u16, 0, 0xD83D, 0xDE00] # lambda, NUL, emoji

proc expectFailure(v: VARIANT, context: string) =
  doAssert v.vt == VT_ERROR and v.scode == NativeValueError, context

proc clear(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear owned value"

proc setText(v: var VARIANT) =
  v.vt = VT_BSTR
  v.bstrVal = SysAllocStringLen(addr TextUnits[0], TextUnits.len)
  doAssert cast[pointer](v.bstrVal) != nil

proc units(v: VARIANT): ptr UncheckedArray[uint16] =
  doAssert v.vt == VT_BSTR and SysStringLen(v.bstrVal) == TextUnits.len, "BSTR length"
  result = cast[ptr UncheckedArray[uint16]](v.bstrVal)

proc checkText(v: VARIANT) =
  let data = units(v)
  for i, u in TextUnits:
    doAssert data[i] == u, "BSTR contents"

block scalarText:
  var retained = emptyCell()
  proc remember(cell: Cell): Cell {.raises: [].} =
    retained = cell
    result = cell
  var input: VARIANT
  setText(input)
  var output = mapWorksheetCells(addr input, remember)
  checkText(output)
  doAssert units(input) != units(output), "independent scalar BSTR"
  units(input)[0] = 65
  clear(input)
  checkText(output)
  clear(output)
  doAssert retained.kind == ckString and retained.text == "λ\0😀", "callback owns decoded text"

block scalarKinds:
  var input: VARIANT
  doAssert mapWorksheetCells(addr input, twice).vt == VT_EMPTY
  input.vt = VT_BSTR
  var empty = mapWorksheetCells(addr input, twice)
  doAssert empty.vt == VT_BSTR and SysStringLen(empty.bstrVal) == 0, "empty text"
  clear(empty)
  for flag in [VARIANT_TRUE, VARIANT_FALSE]:
    input.vt = VT_BOOL
    input.boolVal = flag
    let output = mapWorksheetCells(addr input, twice)
    doAssert output.vt == VT_BOOL and output.boolVal == flag, "Boolean encoding"
  for code in [0x800A07FA'i32, 0x800A07D7'i32, 2042'i32]:
    input.vt = VT_ERROR
    input.scode = code
    let output = mapWorksheetCells(addr input, twice)
    doAssert output.vt == VT_ERROR and output.scode == code, "exact error SCODE"
  template number(tag, field, value, expected: untyped) =
    input.vt = tag
    input.field = value
    let mapped = mapWorksheetCells(addr input, twice)
    doAssert mapped.vt == VT_R8 and mapped.dblVal == 2 * expected.float64, "numeric input tag"
  number(VT_I1, cVal, char(0x80), -128)
  number(VT_UI1, bVal, 255, 255)
  number(VT_I2, iVal, -32000, -32000)
  number(VT_UI2, uiVal, 65000, 65000)
  number(VT_I4, lVal, -2000000, -2000000)
  number(VT_INT, intVal, -2147483647, -2147483647)
  number(VT_UI4, ulVal, -1, 4294967295'i64)
  number(VT_UINT, uintVal, -2, 4294967294'i64)
  number(VT_R4, fltVal, 0.125, 0.125)

proc rectangle(rows, cols: LONG, kind: VARTYPE = VT_VARIANT): VARIANT =
  var bounds = [SAFEARRAYBOUND(cElements: rows, lLbound: -2),
    SAFEARRAYBOUND(cElements: cols, lLbound: 7)]
  result.vt = VT_ARRAY or kind
  result.parray = SafeArrayCreate(kind, 2, addr bounds[0])
  doAssert result.parray != nil, "rectangle setup"

proc at(v: VARIANT, row, col: LONG): ptr VARIANT =
  # Use Automation coordinates as an oracle independent of the mapper's flat traversal.
  var indices = [row, col]
  var data: pointer
  doAssert SafeArrayPtrOfIndex(v.parray, addr indices[0], addr data) == 0, "indexed cell"
  result = cast[ptr VARIANT](data)

proc checkShape(v: VARIANT, rows, cols: LONG) =
  doAssert v.vt == ArrayTag and SafeArrayGetDim(v.parray) == 2, "rectangular result"
  for i, size in [rows, cols]:
    var lo, hi: LONG
    doAssert SafeArrayGetLBound(v.parray, UINT(i + 1), addr lo) == 0
    doAssert SafeArrayGetUBound(v.parray, UINT(i + 1), addr hi) == 0
    doAssert lo == 1 and hi == size, "one-based axis and orientation"

for sourceFirst in [true, false]:
  var input = rectangle(2, 3)
  at(input, -2, 7)[].vt = VT_R8
  at(input, -2, 7)[].dblVal = -3.5
  setText(at(input, -2, 8)[])
  at(input, -1, 7)[].vt = VT_BOOL
  at(input, -1, 7)[].boolVal = VARIANT_TRUE
  for col, code in [0x800A07FA'i32, 0x800A07D7'i32]:
    let slot = at(input, -1, LONG(col + 8))
    slot[].vt = VT_ERROR
    slot[].scode = code
  var output = mapWorksheetCells(addr input, twice)
  checkShape(output, 2, 3)
  doAssert output.parray != input.parray, "fresh SAFEARRAY"
  doAssert at(output, 1, 1)[].vt == VT_R8 and at(output, 1, 1)[].dblVal == -7
  doAssert at(output, 1, 3)[].vt == VT_EMPTY
  doAssert at(output, 2, 1)[].vt == VT_BOOL and at(output, 2, 1)[].boolVal == VARIANT_TRUE
  for col, code in [0x800A07FA'i32, 0x800A07D7'i32]:
    let slot = at(output, 2, LONG(col + 2))
    doAssert slot[].vt == VT_ERROR and slot[].scode == code
  checkText(at(output, 1, 2)[])
  doAssert units(at(input, -2, 8)[]) != units(at(output, 1, 2)[]), "independent array BSTR"
  if sourceFirst:
    units(at(input, -2, 8)[])[0] = 65
    clear(input)
    checkText(at(output, 1, 2)[])
    clear(output)
  else:
    units(at(output, 1, 2)[])[0] = 66
    clear(output)
    checkText(at(input, -2, 8)[])
    doAssert at(input, -2, 7)[].dblVal == -3.5, "borrowed numeric cell"
    clear(input)

for shape in [[1'i32, 1], [1'i32, 4], [3'i32, 1], [0'i32, 2]]:
  var input = rectangle(shape[0], shape[1])
  var output = mapWorksheetCells(addr input, twice)
  checkShape(output, shape[0], shape[1])
  clear(output)
  clear(input)

block unsupported:
  var input: VARIANT
  for tag in [VT_DISPATCH, VT_UNKNOWN, VT_BYREF or VT_R8, VT_ARRAY or VT_DISPATCH, VT_NULL]:
    input.vt = VARTYPE(tag)
    expectFailure(mapWorksheetCells(addr input, twice), "unsupported scalar tag")
    doAssert input.vt == VARTYPE(tag), "borrowed tag"
  expectFailure(mapWorksheetCells(nil, twice), "missing input")
  input.vt = VT_EMPTY
  expectFailure(mapWorksheetCells(addr input, nil), "missing callback")
  input.vt = ArrayTag
  expectFailure(mapWorksheetCells(addr input, twice), "missing SAFEARRAY")
  var bounds = [SAFEARRAYBOUND(cElements: 1), SAFEARRAYBOUND(cElements: 1),
    SAFEARRAYBOUND(cElements: 1)]
  for rank in [1, 3]:
    input.vt = ArrayTag
    input.parray = SafeArrayCreate(VT_VARIANT, UINT(rank), addr bounds[0])
    doAssert input.parray != nil
    expectFailure(mapWorksheetCells(addr input, twice), "wrong rank " & $rank)
    clear(input)
  input = rectangle(2, 2)
  setText(at(input, -2, 7)[])
  let last = at(input, -1, 8)
  for tag in [VT_UNKNOWN, VT_DISPATCH, VT_BYREF or VT_I2, ArrayTag]:
    last[].vt = VARTYPE(tag) # Tag-only fixtures with a zero payload.
    expectFailure(mapWorksheetCells(addr input, twice), "unsupported inner tag")
    doAssert last[].vt == VARTYPE(tag) and input.parray.cLocks == 0, "borrowed array after rejection"
    checkText(at(input, -2, 7)[])
  last[].vt = VT_EMPTY
  clear(input)

block conversions:
  var input: VARIANT
  var unpaired = 0xD800'u16
  input.vt = VT_BSTR
  input.bstrVal = SysAllocStringLen(addr unpaired, 1)
  expectFailure(mapWorksheetCells(addr input, twice), "invalid UTF-16")
  clear(input)
  var grid = rectangle(1, 2)
  let odd = at(grid, -2, 8)
  var oddBytes = [byte('A'), 0'u8, byte('B')]
  odd[].vt = VT_BSTR
  odd[].bstrVal = SysAllocStringByteLen(cast[LPCSTR](addr oddBytes[0]), 3)
  doAssert cast[pointer](odd[].bstrVal) != nil, "odd-byte BSTR setup"
  expectFailure(mapWorksheetCells(odd, twice), "odd-byte BSTR")
  expectFailure(mapWorksheetCells(addr grid, twice), "odd-byte BSTR in rectangle")
  clear(grid)
  proc invalidText(cell: Cell): Cell {.raises: [].} = stringCell("\xff")
  expectFailure(mapWorksheetCells(addr input, invalidText), "invalid UTF-8")

block arrayDescriptor:
  var typed = rectangle(0, 1, VT_I4)
  let typedSize = typed.parray.cbElements
  typed.parray.cbElements = ULONG(sizeof(VARIANT))
  typed.vt = ArrayTag
  expectFailure(mapWorksheetCells(addr typed, twice), "descriptor element type")
  typed.parray.cbElements = typedSize
  typed.vt = VT_ARRAY or VT_I4
  clear(typed)
  var input = rectangle(2, 3)
  let sa = input.parray
  let size = sa.cbElements
  sa.cbElements = 1
  expectFailure(mapWorksheetCells(addr input, twice), "descriptor element size")
  sa.cbElements = size
  let storage = sa.pvData
  sa.pvData = nil
  expectFailure(mapWorksheetCells(addr input, twice), "missing slot storage")
  sa.pvData = storage
  let lower = sa.rgsabound[0].lLbound
  sa.rgsabound[0].lLbound = high(LONG)
  expectFailure(mapWorksheetCells(addr input, twice), "unrepresentable bound")
  sa.rgsabound[0].lLbound = lower
  doAssert sa.cLocks == 0, "descriptor unlocked"
  clear(input)

checkAutomationFailures()
echo "Worksheet value mapping passed"
