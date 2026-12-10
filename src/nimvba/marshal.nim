## Reads worksheet values borrowed from the caller.
##
## ``borrow`` locks a scalar or a one- or two-dimensional array for the life of
## the returned view. It follows a by-reference Variant, scalar or array, and
## it never copies, clears or writes the caller's value. Destroying the view
## unlocks the array. ``cellAt``, ``numberAt``, ``textAt`` and ``boolAt`` read
## one zero-based cell.

import winim/inc/[objbase, windef, winnls]
import nimvba/cell

type
  MarshalError* = object of ValueError ## A worksheet value could not be read.
  Borrow* = object ## A locked view of one borrowed worksheet value. It cannot be copied.
    locked: bool
    sa: ptr SAFEARRAY
    data: pointer
    vt: VARTYPE
    rows: int
    cols: int
    rank: int
    elemSize: int
    variantElems: bool
  Form = enum
    fVariant, fRaw, fArray
  Resolved = object
    form: Form
    vt: VARTYPE
    sa: ptr SAFEARRAY
    p: pointer
  Elem = object
    raw: bool
    vt: VARTYPE
    p: pointer
  Num = object
    exact: bool
    i: int64
    f: float64

proc `=destroy`*(b: var Borrow) =
  ## Unlocks the worksheet array held by this view.
  if b.locked and b.sa != nil:
    discard SafeArrayUnaccessData(b.sa)
    b.locked = false
    b.sa = nil

proc `=wasMoved`*(b: var Borrow) =
  ## Clears a moved-from view so its destructor does not unlock.
  b.locked = false
  b.sa = nil
  b.data = nil

proc `=copy`*(dest: var Borrow; src: Borrow) {.error.}
proc `=dup`*(src: Borrow): Borrow {.error.}

const ExactIntLimit = 9007199254740992.0

proc hasByRef(vt: VARTYPE): bool {.inline.} =
  (vt and VT_BYREF.uint16) != 0

proc isArrayTag(vt: VARTYPE): bool {.inline.} =
  (vt and VT_ARRAY.uint16) != 0

proc baseType(vt: VARTYPE): VARTYPE {.inline.} =
  VARTYPE(vt and not (VT_BYREF.uint16 or VT_ARRAY.uint16))

proc place(row, col: int): string =
  "row " & $(row + 1) & ", column " & $(col + 1)

proc kindName(vt: VARTYPE): string =
  case vt
  of VT_EMPTY: "Empty"
  of VT_BSTR: "text"
  of VT_BOOL: "a Boolean"
  of VT_ERROR: "an error"
  of VT_DISPATCH, VT_UNKNOWN: "an object"
  of VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT, VT_R4, VT_R8,
      VT_DATE, VT_CY:
    "a number"
  else: "an unsupported value"

proc refuse(row, col: int; vt: VARTYPE; expected: string) =
  raise newException(MarshalError, place(row, col) & " holds " & kindName(vt) & ", expected " &
    expected)

proc refuseInteger(row, col: int; what: string) =
  raise newException(MarshalError, place(row, col) & " holds a number that is not " & what)

proc scalarSupported(vt: VARTYPE): bool =
  case vt
  of VT_EMPTY, VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT, VT_R4,
      VT_R8, VT_CY, VT_DATE, VT_BSTR, VT_ERROR, VT_BOOL:
    true
  else: false

proc arraySupported(vt: VARTYPE): bool =
  case vt
  of VT_VARIANT, VT_R8, VT_R4, VT_I2, VT_I4, VT_I8, VT_UI1, VT_BOOL, VT_BSTR, VT_DATE, VT_CY:
    true
  else: false

proc elementSize(vt: VARTYPE): int =
  case vt
  of VT_UI1: 1
  of VT_I2, VT_BOOL: 2
  of VT_I4, VT_R4: 4
  of VT_I8, VT_R8, VT_DATE, VT_CY: 8
  of VT_BSTR: sizeof(BSTR)
  of VT_VARIANT: sizeof(VARIANT)
  else: 0

proc resolveByRef(src: ptr VARIANT): Resolved =
  ## Follows Variant, typed-scalar and array references to the value VBA passed.
  if src == nil:
    raise newException(MarshalError, "missing worksheet value")
  var cur = src
  var hops = 0
  while cur != nil and hasByRef(cur[].vt) and not isArrayTag(cur[].vt) and
      baseType(cur[].vt) == VT_VARIANT:
    cur = cur[].pvarVal
    inc hops
    if hops > 8:
      raise newException(MarshalError, "missing worksheet value")
  if cur == nil:
    raise newException(MarshalError, "missing worksheet value")
  let vt = cur[].vt
  if isArrayTag(vt):
    var sa: ptr SAFEARRAY
    if hasByRef(vt):
      if cur[].pparray == nil or cur[].pparray[] == nil:
        raise newException(MarshalError, "missing worksheet array")
      sa = cur[].pparray[]
    else:
      if cur[].parray == nil:
        raise newException(MarshalError, "missing worksheet array")
      sa = cur[].parray
    var kind: VARTYPE
    if SafeArrayGetVartype(sa, addr kind) < 0:
      raise newException(MarshalError, "the worksheet array type does not match its contents")
    let tagged = baseType(vt)
    if tagged != 0 and tagged != kind:
      raise newException(MarshalError, "the worksheet array type does not match its contents")
    result = Resolved(form: fArray, vt: kind, sa: sa)
  elif hasByRef(vt):
    if cur[].byref == nil:
      raise newException(MarshalError, "missing worksheet value")
    result = Resolved(form: fRaw, vt: baseType(vt), p: cur[].byref)
  else:
    result = Resolved(form: fVariant, vt: vt, p: cast[pointer](cur))

proc axisLen(sa: ptr SAFEARRAY; axis: UINT): int =
  var lower, upper: LONG
  if SafeArrayGetLBound(sa, axis, addr lower) < 0 or SafeArrayGetUBound(sa, axis, addr upper) < 0:
    raise newException(MarshalError, "the worksheet array bounds could not be read")
  if upper < lower:
    return 0
  let n = upper.int64 - lower.int64 + 1
  if n > high(int).int64:
    raise newException(MarshalError, "the worksheet array is too large")
  result = int(n)

proc product(rows, cols: int): int =
  if rows < 0 or cols < 0 or (rows > 0 and cols > high(int) div rows):
    raise newException(MarshalError, "the worksheet array is too large")
  result = rows * cols

proc lockArray(found: Resolved; dest: var Borrow) =
  let sa = found.sa
  if sa == nil:
    raise newException(MarshalError, "missing worksheet array")
  let vt = found.vt
  if vt == VT_DISPATCH or vt == VT_UNKNOWN:
    raise newException(MarshalError, "a worksheet value cannot be an object")
  if not arraySupported(vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  let dims = int(SafeArrayGetDim(sa))
  if dims != 1 and dims != 2:
    raise newException(MarshalError, "the worksheet array has " & $dims & " dimensions")
  let size = elementSize(vt)
  if size == 0 or int(SafeArrayGetElemsize(sa)) != size:
    raise newException(MarshalError, "the worksheet array element size is wrong")
  let rows = if dims == 1: 1 else: axisLen(sa, 1)
  let cols = if dims == 1: axisLen(sa, 1) else: axisLen(sa, 2)
  let count = product(rows, cols)
  if count > 0 and size > high(int) div count:
    raise newException(MarshalError, "the worksheet array is too large")
  var data: pointer
  if SafeArrayAccessData(sa, addr data) < 0:
    raise newException(MarshalError, "the worksheet array could not be locked")
  dest.locked = true
  dest.sa = sa
  dest.data = data
  dest.vt = vt
  dest.rows = rows
  dest.cols = cols
  dest.rank = dims
  dest.elemSize = size
  dest.variantElems = vt == VT_VARIANT
  if count > 0 and data == nil:
    raise newException(MarshalError, "the worksheet array could not be locked")

proc acceptScalar(found: Resolved; dest: var Borrow) =
  if hasByRef(found.vt) or isArrayTag(found.vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  if found.vt == VT_DISPATCH or found.vt == VT_UNKNOWN:
    raise newException(MarshalError, "a worksheet value cannot be an object")
  if not scalarSupported(found.vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  dest.vt = found.vt
  dest.rows = 1
  dest.cols = 1
  dest.rank = 0
  dest.elemSize = elementSize(found.vt)
  dest.variantElems = found.form != fRaw
  dest.data = found.p

proc borrow*(src: ptr VARIANT): Borrow =
  ## Borrows the Variant VBA passed by reference.
  ## A scalar, a one-dimensional array or a two-dimensional array of Variants or
  ## of a typed element is accepted, including any lower bound. An object, an
  ## unknown type or more than two dimensions is an argument error. The view
  ## unlocks the array when it is destroyed.
  result = Borrow(locked: false)
  if src == nil:
    raise newException(MarshalError, "missing worksheet value")
  let found = resolveByRef(src)
  if found.form == fArray:
    lockArray(found, result)
  else:
    acceptScalar(found, result)

proc openVariant(start: ptr VARIANT; row, col: int): Elem =
  if start == nil:
    raise newException(MarshalError, place(row, col) & " is missing")
  var cur = start
  var hops = 0
  while cur != nil and hasByRef(cur[].vt) and not isArrayTag(cur[].vt) and
      baseType(cur[].vt) == VT_VARIANT:
    cur = cur[].pvarVal
    inc hops
    if hops > 8:
      raise newException(MarshalError, place(row, col) & " is missing")
  if cur == nil:
    raise newException(MarshalError, place(row, col) & " is missing")
  let vt = cur[].vt
  if isArrayTag(vt):
    raise newException(MarshalError, place(row, col) & " holds an array, expected a cell")
  if hasByRef(vt):
    if cur[].byref == nil:
      raise newException(MarshalError, place(row, col) & " is missing")
    return Elem(raw: true, vt: baseType(vt), p: cur[].byref)
  result = Elem(raw: false, vt: vt, p: cast[pointer](cur))

proc openElem(view: Borrow; row, col: int): Elem =
  if row < 0 or col < 0 or row >= view.rows or col >= view.cols:
    raise newException(MarshalError, place(row, col) & " is outside the worksheet value")
  if view.rank == 0:
    if view.variantElems:
      return openVariant(cast[ptr VARIANT](view.data), row, col)
    return Elem(raw: true, vt: view.vt, p: view.data)
  let index = col * view.rows + row
  let slot = cast[uint](view.data) + uint(index) * uint(view.elemSize)
  if view.variantElems:
    return openVariant(cast[ptr VARIANT](slot), row, col)
  result = Elem(raw: true, vt: view.vt, p: cast[pointer](slot))

proc i8Of(e: Elem): int8 =
  if e.raw: cast[int8](cast[ptr uint8](e.p)[])
  else: cast[int8](cast[ptr VARIANT](e.p)[].cVal)

proc u8Of(e: Elem): uint8 =
  if e.raw: cast[ptr uint8](e.p)[]
  else: cast[ptr VARIANT](e.p)[].bVal

proc i16Of(e: Elem): int16 =
  if e.raw: cast[ptr int16](e.p)[]
  else: cast[ptr VARIANT](e.p)[].iVal

proc u16Of(e: Elem): uint16 =
  if e.raw: cast[ptr uint16](e.p)[]
  else: cast[ptr VARIANT](e.p)[].uiVal

proc i32Of(e: Elem): int32 =
  if e.raw: cast[ptr int32](e.p)[]
  else: cast[ptr VARIANT](e.p)[].lVal

proc u32Of(e: Elem): uint32 =
  if e.raw: cast[ptr uint32](e.p)[]
  else: cast[uint32](cast[ptr VARIANT](e.p)[].ulVal)

proc i64Of(e: Elem): int64 =
  if e.raw: cast[ptr int64](e.p)[]
  else: cast[ptr VARIANT](e.p)[].llVal

proc f32Of(e: Elem): float32 =
  if e.raw: cast[ptr float32](e.p)[]
  else: cast[ptr VARIANT](e.p)[].fltVal

proc f64Of(e: Elem): float64 =
  if e.raw: cast[ptr float64](e.p)[]
  else: cast[ptr VARIANT](e.p)[].dblVal

proc boolOf(e: Elem): int16 =
  if e.raw: cast[ptr int16](e.p)[]
  else: cast[ptr VARIANT](e.p)[].boolVal

proc bstrOf(e: Elem): BSTR =
  if e.raw: cast[ptr BSTR](e.p)[]
  else: cast[ptr VARIANT](e.p)[].bstrVal

proc scodeOf(e: Elem): int32 =
  if e.raw: cast[ptr int32](e.p)[]
  else: cast[ptr VARIANT](e.p)[].scode

proc asNumber(e: Elem; row, col: int): Num =
  case e.vt
  of VT_I1:
    let i = i8Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_UI1:
    let i = u8Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_I2:
    let i = i16Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_UI2:
    let i = u16Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_I4, VT_INT:
    let i = i32Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_UI4, VT_UINT:
    let i = u32Of(e).int64
    result = Num(exact: true, i: i, f: i.float64)
  of VT_I8:
    let i = i64Of(e)
    result = Num(exact: true, i: i, f: i.float64)
  of VT_CY:
    let raw = i64Of(e)
    if raw mod 10_000 == 0:
      let i = raw div 10_000
      result = Num(exact: true, i: i, f: i.float64)
    else:
      result = Num(exact: false, f: raw.float64 / 10_000.0)
  of VT_R4:
    result = Num(exact: false, f: f32Of(e).float64)
  of VT_R8, VT_DATE:
    result = Num(exact: false, f: f64Of(e))
  else:
    raise newException(MarshalError, place(row, col) &
      " holds an unsupported value, expected a number")

proc openedNumber(view: var Borrow; row, col: int): Elem =
  result = openElem(view, row, col)
  if result.vt == VT_DISPATCH or result.vt == VT_UNKNOWN:
    raise newException(MarshalError, place(row, col) & " holds an object, expected a number")
  # Empty, text, Boolean and error cells are not numbers.
  if result.vt == VT_EMPTY or result.vt == VT_BSTR or result.vt == VT_BOOL or result.vt == VT_ERROR:
    refuse(row, col, result.vt, "a number")

proc numberAt*(view: var Borrow; row, col: int): float64 =
  ## Returns the cell as a float64. Dates and currency count as numbers.
  ## Empty, text, a Boolean and an error fail, naming the cell with one-based
  ## coordinates. An integer wider than the exact float64 range is rounded.
  let e = openedNumber(view, row, col)
  result = asNumber(e, row, col).f

proc integerAt(view: var Borrow; row, col: int; lo, hi: int64; what: string): int64 =
  let e = openedNumber(view, row, col)
  let n = asNumber(e, row, col)
  if n.exact:
    if n.i < lo or n.i > hi:
      refuseInteger(row, col, what)
    return n.i
  if n.f != n.f or n.f < -ExactIntLimit or n.f > ExactIntLimit:
    refuseInteger(row, col, what)
  let i = int64(n.f)
  if i.float64 != n.f or i < lo or i > hi:
    refuseInteger(row, col, what)
  result = i

proc readText(text: BSTR; row, col: int): string =
  if cast[pointer](text) == nil:
    return ""
  if SysStringByteLen(text) mod 2 != 0:
    raise newException(MarshalError, place(row, col) & " holds text with a broken length")
  let units = SysStringLen(text)
  if units == 0:
    return ""
  if units.int64 > high(int32).int64:
    raise newException(MarshalError, place(row, col) & " holds text that is not valid Unicode")
  let data = cast[ptr WCHAR](text)
  let wide = int32(units)
  let bytes = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, data, wide, nil, 0, nil, nil)
  if bytes <= 0:
    raise newException(MarshalError, place(row, col) & " holds text that is not valid Unicode")
  result = newString(bytes)
  if WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, data, wide, addr result[0], bytes, nil,
      nil) != bytes:
    raise newException(MarshalError, place(row, col) & " holds text that is not valid Unicode")

proc textAt*(view: var Borrow; row, col: int): string =
  ## Returns the cell's text as UTF-8. Only a string cell is accepted.
  ## Embedded NUL bytes are kept. Invalid UTF-16 is an error. A null string is empty.
  let e = openElem(view, row, col)
  if e.vt != VT_BSTR:
    refuse(row, col, e.vt, "text")
  result = readText(bstrOf(e), row, col)

proc boolAt*(view: var Borrow; row, col: int): bool =
  ## Returns the cell's Boolean. Only a Boolean cell is accepted.
  ## Any non-zero Boolean is true.
  let e = openElem(view, row, col)
  if e.vt != VT_BOOL:
    refuse(row, col, e.vt, "a Boolean")
  result = boolOf(e) != VARIANT_FALSE

proc cellAt*(view: var Borrow; row, col: int): Cell =
  ## Returns the cell, keeping Empty and the error code exact.
  ## Dates and currency are numbers. Text keeps embedded NUL bytes.
  let e = openElem(view, row, col)
  case e.vt
  of VT_EMPTY: result = emptyCell()
  of VT_BOOL: result = booleanCell(boolOf(e) != VARIANT_FALSE)
  of VT_ERROR: result = errorCell(scodeOf(e))
  of VT_BSTR: result = stringCell(readText(bstrOf(e), row, col))
  of VT_DISPATCH, VT_UNKNOWN:
    raise newException(MarshalError, place(row, col) & " holds an object")
  of VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT, VT_R4, VT_R8, VT_DATE,
      VT_CY:
    result = numberCell(asNumber(e, row, col).f)
  else:
    raise newException(MarshalError, place(row, col) & " holds an unsupported value")

