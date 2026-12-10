## Reads worksheet values borrowed from the caller.
##
## ``borrow`` locks a scalar or a one- or two-dimensional array for the life of
## the returned view. It follows a by-reference Variant, scalar or array, and
## it never copies, clears or writes the caller's value. Destroying the view
## unlocks the array.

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

