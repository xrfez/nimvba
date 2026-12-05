## Exercise native failures that valid small fixtures cannot trigger on demand.
## Ignoring a failed conversion, allocation or unlock, moving the size check after
## data access, or omitting owned partial-result cleanup breaks the corresponding assertion.
import std/assertions
import winim/inc/[windef, winnls, objbase]

type Fault = enum
  noFault, decodeFill, encodeFill, allocText, allocArray, unlockArray, byteExtent, partialArray

var
  fault: Fault
  accesses: int
  clearedPartialArrays: int

proc VariantClear(value: ptr VARIANT): HRESULT =
  if fault != partialArray: return objbase.VariantClear(value)
  doAssert value[].vt == (VT_ARRAY or VT_VARIANT)
  var data: pointer
  doAssert objbase.SafeArrayAccessData(value[].parray, addr data) == 0
  let first = cast[ptr VARIANT](data)
  doAssert first[].vt == VT_BSTR and SysStringLen(first[].bstrVal) == 1, "owned partial BSTR"
  doAssert objbase.SafeArrayUnaccessData(value[].parray) == 0
  result = objbase.VariantClear(value)
  doAssert result == 0, "partial array cleanup succeeded"
  inc clearedPartialArrays

# Only this inclusion of the adapter sees the injected return values.
proc WideCharToMultiByte(cp: UINT, flags: DWORD, p: LPCWCH, n: int32, dest: LPSTR, size: int32,
    defaultChar: LPCCH, used: LPBOOL): int32 =
  if fault == decodeFill and dest != nil: return 0
  result = winnls.WideCharToMultiByte(cp, flags, p, n, dest, size, defaultChar, used)

proc MultiByteToWideChar(cp: UINT, flags: DWORD, p: LPCCH, n: int32, dest: LPWSTR,
    size: int32): int32 =
  if fault == encodeFill and dest != nil: return 0
  result = winnls.MultiByteToWideChar(cp, flags, p, n, dest, size)

proc SysAllocStringLen(p: ptr OLECHAR, n: UINT): BSTR =
  if fault == allocText: return cast[BSTR](nil)
  result = objbase.SysAllocStringLen(p, n)

proc SafeArrayCreate(kind: VARTYPE, dims: UINT, bounds: ptr SAFEARRAYBOUND): ptr SAFEARRAY =
  if fault == allocArray: return nil
  result = objbase.SafeArrayCreate(kind, dims, bounds)

proc SafeArrayAccessData(sa: ptr SAFEARRAY, p: ptr pointer): HRESULT =
  inc accesses
  if fault == byteExtent: return -1
  result = objbase.SafeArrayAccessData(sa, p)

proc SafeArrayUnaccessData(sa: ptr SAFEARRAY): HRESULT =
  result = objbase.SafeArrayUnaccessData(sa)
  if fault == unlockArray: result = -1

include "../../src/nimvba/worksheet"

proc checkAutomationFailures*() =
  proc identity(c: Cell): Cell {.raises: [].} = c
  template expectFailure(v: var VARIANT) =
    let output = mapWorksheetCells(addr v, identity)
    doAssert output.vt == VT_ERROR and output.scode == -2146826273'i32, $fault

  for failure in [decodeFill, encodeFill, allocText]:
    var input: VARIANT
    input.vt = VT_BSTR
    if failure != allocText:
      var unit = uint16('x')
      input.bstrVal = objbase.SysAllocStringLen(addr unit, 1)
      doAssert cast[pointer](input.bstrVal) != nil
    fault = failure
    expectFailure(input)
    doAssert VariantClear(addr input) == 0

  var bounds = [SAFEARRAYBOUND(cElements: 1), SAFEARRAYBOUND(cElements: 1)]
  var input: VARIANT
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = objbase.SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert input.parray != nil
  let axes = cast[ptr UncheckedArray[SAFEARRAYBOUND]](addr input.parray.rgsabound[0])
  for failure in [unlockArray, allocArray, byteExtent]:
    fault = failure
    accesses = 0
    if failure == byteExtent:
      for i in 0..1: axes[i].cElements = high(LONG)
    expectFailure(input)
    if failure == allocArray:
      doAssert accesses == 1, "access after failed allocation"
    if failure == byteExtent:
      doAssert accesses == 0, "access before validating size"
      for i in 0..1: axes[i].cElements = 1

  fault = noFault
  doAssert VariantClear(addr input) == 0

  # The first slot owns text when the second slot rejects the rectangle.
  bounds[1].cElements = 2
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = objbase.SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert input.parray != nil
  var unit = uint16('x')
  var data: pointer
  doAssert SafeArrayAccessData(input.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[VARIANT]](data)
  slots[0].vt = VT_BSTR
  slots[0].bstrVal = objbase.SysAllocStringLen(addr unit, 1)
  doAssert cast[pointer](slots[0].bstrVal) != nil
  slots[1].vt = VT_UNKNOWN
  clearedPartialArrays = 0
  fault = partialArray
  expectFailure(input)
  doAssert clearedPartialArrays == 1, "owned partial array cleared"
  doAssert slots[0].vt == VT_BSTR and SysStringLen(slots[0].bstrVal) == 1
  doAssert cast[ptr uint16](slots[0].bstrVal)[] == unit, "borrowed text preserved"
  doAssert slots[1].vt == VT_UNKNOWN, "borrowed tag preserved"
  doAssert SafeArrayUnaccessData(input.parray) == 0
  fault = noFault
  doAssert VariantClear(addr input) == 0
