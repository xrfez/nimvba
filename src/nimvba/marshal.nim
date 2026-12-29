## Reads and writes worksheet values. Internal to the library, not an API for
## users: generated stubs read an argument through ``read[T](src: ptr VARIANT)``.
##
## ``withBorrow`` locks a scalar or a one- or two-dimensional array for the
## length of its block and names a view of it there. It follows a by-reference
## Variant, scalar or array, and it never copies, clears or writes the caller's
## value. Copying, moving or returning the view is a compile error. ``addr``,
## ``swap``, a ``{.cursor.}`` variable and a closure are not prevented and leave a
## dangling view. The array
## is unlocked in every case. ``cellAt``,
## ``numberAt``, ``textAt`` and ``boolAt`` read one zero-based cell. ``read``
## builds a Nim value from the whole view.
## Indexing starts at the first element, whatever the array's lower bound is.
## A one-dimensional array is one row; an empty one, read as a table, is zero rows.
##
## ``write`` builds a fresh value into an empty result Variant. A sequence is a
## fresh 1-based array: numbers are doubles, and bool, text and Cell are
## Variants. A failure frees every BSTR and array already made and leaves that
## Variant as it arrived. ``replace`` builds a replacement completely, and only
## then moves the new one in and frees the caller's old value; ``prepare`` and
## ``commit`` are its two halves, for several write-back arguments at once.

when defined(nimvbaFaults):
  include nimvba/faultcalls
else:
  import winim/inc/[objbase, windef, winerror]
import nimvba/cell
from nimvba/cell {.all.} import tryNumber, nfNone, nfErrorCell
type
  MarshalError* = object of ValueError ## A worksheet value could not be read or written.
  Borrow* = object
    ## A view of one borrowed worksheet value, valid inside its `withBorrow`.
    data: pointer
    vt: VARTYPE
    rows: int
    cols: int
    rank: int
    elemSize: int
    variantElems: bool

  Form = enum
    fVariant
    fRaw
    fArray

  Resolved = object
    form: Form
    vt: VARTYPE
    sa: ptr SAFEARRAY
    p: pointer

  Elem = object
    raw: bool
    vt: VARTYPE
    p: pointer

  CellLocation = object
    rank, row, col: int

  Num = object
    exact: bool
    i: int64
    f: float64

proc `=copy`*(dest: var Borrow, src: Borrow) {.error.}
  ## A view cannot be copied: it points into the caller's value.

proc `=dup`*(src: Borrow): Borrow {.error.}
  ## A view cannot be duplicated: it points into the caller's value.

proc `=sink`*(dest: var Borrow, src: Borrow) {.error.}
  ## A view cannot be moved into another variable: it is valid only inside its
  ## `withBorrow` block.

type Replacement* = object
  ## A value built for a caller's Variant by `prepare` and checked against it, not yet
  ## swapped in: `commit` does that. It cannot be copied; one dropped without `commit`
  ## frees what it built and leaves the caller's Variant as it was. After `commit` it
  ## holds the caller's old value and frees that when it is destroyed.
  dest: ptr VARIANT
  built: VARIANT
  ready: bool ## built and not swapped in: `built` is owned here
  old: VARIANT ## after `commit`: the caller's old value, owned here
  oldArray: ptr SAFEARRAY ## after `commit` into a typed array: its old array, owned here

proc `=destroy`*(r: Replacement) =
  ## Frees what the replacement still owns: the value `prepare` built when it was not
  ## committed, or, after `commit`, the old value it took out of the caller's Variant. It
  ## never touches the caller's Variant. If Windows refuses to free a value, nothing safe
  ## is left to do and that value is leaked.
  if r.ready:
    discard VariantClear(addr r.built)
  if r.oldArray != nil:
    discard SafeArrayDestroy(r.oldArray)
  elif r.old.vt != VT_EMPTY:
    discard VariantClear(addr r.old)

proc `=wasMoved`*(r: var Replacement) =
  ## Marks a moved-from replacement as owning nothing, so only the destination of the move
  ## frees the built value. `commit` of the moved-from one is refused.
  r.ready = false
  r.oldArray = nil
  r.old.vt = VT_EMPTY

proc `=copy`*(dest: var Replacement, src: Replacement) {.error.}
  ## A replacement cannot be copied: two would own, and free, one built value. Move it.

proc `=dup`*(src: Replacement): Replacement {.error.}
  ## A replacement cannot be duplicated, for the same reason as `=copy`. Move it.

const ExactIntLimit = 9007199254740992.0

proc hasByRef(vt: VARTYPE): bool {.inline.} =
  (vt and VT_BYREF.uint16) != 0

proc isArrayTag(vt: VARTYPE): bool {.inline.} =
  (vt and VT_ARRAY.uint16) != 0

proc baseType(vt: VARTYPE): VARTYPE {.inline.} =
  VARTYPE(vt and not (VT_BYREF.uint16 or VT_ARRAY.uint16))

proc place(row, col: int): string =
  "row " & $(row + 1) & ", column " & $(col + 1)

func location(view: Borrow, row, col: int): CellLocation {.inline.} =
  CellLocation(rank: view.rank, row: row, col: col)

proc located(where: CellLocation): string =
  # Format the coordinates only when building an error message.
  if where.rank == 0:
    "the value"
  else:
    place(where.row, where.col)

proc kindName(vt: VARTYPE): string =
  case vt
  of VT_EMPTY:
    "Empty"
  of VT_NULL:
    "Null"
  of VT_DECIMAL:
    "a Decimal"
  of VT_BSTR:
    "text"
  of VT_BOOL:
    "a Boolean"
  of VT_ERROR:
    "an error"
  of VT_DISPATCH, VT_UNKNOWN:
    "an object"
  of VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT, VT_R4, VT_R8,
      VT_DATE, VT_CY:
    "a number"
  else:
    "an unsupported value"

proc refuse(where: CellLocation, kind, expected: string) =
  raise newException(
    MarshalError, located(where) & " holds " & kind & ", expected " & expected
  )

proc refuseInteger(where: CellLocation, what: string) =
  raise
    newException(MarshalError, located(where) & " holds a number that is not " & what)

proc scalarSupported(vt: VARTYPE): bool =
  case vt
  of VT_EMPTY, VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT,
      VT_R4, VT_R8, VT_CY, VT_DATE, VT_BSTR, VT_ERROR, VT_BOOL, VT_NULL, VT_DECIMAL:
    true
  else:
    false

proc arraySupported(vt: VARTYPE): bool =
  case vt
  of VT_VARIANT, VT_R8, VT_R4, VT_I2, VT_I4, VT_I8, VT_UI1, VT_BOOL, VT_BSTR, VT_DATE,
      VT_CY:
    true
  else:
    false

proc elementSize(vt: VARTYPE): int =
  case vt
  of VT_UI1:
    1
  of VT_I2, VT_BOOL:
    2
  of VT_I4, VT_R4:
    4
  of VT_I8, VT_R8, VT_DATE, VT_CY:
    8
  of VT_BSTR:
    sizeof(BSTR)
  of VT_VARIANT:
    sizeof(VARIANT)
  else:
    0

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
    var sa: ptr SAFEARRAY = nil
    if hasByRef(vt):
      if cur[].pparray == nil:
        raise newException(MarshalError, "missing worksheet array")
      sa = cur[].pparray[]
    else:
      sa = cur[].parray
    if sa == nil:
      # A dynamic array that was never dimensioned has no descriptor.
      return Resolved(form: fArray, vt: baseType(vt), sa: nil)
    var kind: VARTYPE
    if SafeArrayGetVartype(sa, addr kind) < 0:
      raise newException(
        MarshalError, "the worksheet array type does not match its contents"
      )
    let tagged = baseType(vt)
    if tagged != 0 and tagged != kind:
      raise newException(
        MarshalError, "the worksheet array type does not match its contents"
      )
    result = Resolved(form: fArray, vt: kind, sa: sa)
  elif hasByRef(vt):
    if cur[].byref == nil:
      raise newException(MarshalError, "missing worksheet value")
    result = Resolved(form: fRaw, vt: baseType(vt), p: cur[].byref)
  else:
    result = Resolved(form: fVariant, vt: vt, p: cast[pointer](cur))

proc axisLen(sa: ptr SAFEARRAY, axis: UINT): int =
  var lower, upper: LONG
  if SafeArrayGetLBound(sa, axis, addr lower) < 0 or
      SafeArrayGetUBound(sa, axis, addr upper) < 0:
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

proc lockArray(found: Resolved, dest: var Borrow): ptr SAFEARRAY =
  ## Returns the array it locked, or nil when there is nothing to lock.
  result = nil
  let sa = found.sa
  let vt = found.vt
  if vt == VT_DISPATCH or vt == VT_UNKNOWN:
    raise newException(MarshalError, "a worksheet value cannot be an object")
  if not arraySupported(vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  if sa == nil:
    # Never dimensioned: no rows and nothing to lock.
    dest.vt = vt
    dest.rank = 2
    dest.elemSize = elementSize(vt)
    dest.variantElems = vt == VT_VARIANT
    return
  let dims = int(SafeArrayGetDim(sa))
  if dims != 1 and dims != 2:
    raise newException(MarshalError, "the worksheet array has " & $dims & " dimensions")
  let size = elementSize(vt)
  if size == 0 or int(SafeArrayGetElemsize(sa)) != size:
    raise newException(MarshalError, "the worksheet array element size is wrong")
  let rows =
    if dims == 1:
      1
    else:
      axisLen(sa, 1)
  let cols =
    if dims == 1:
      axisLen(sa, 1)
    else:
      axisLen(sa, 2)
  let count = product(rows, cols)
  if count > 0 and size > high(int) div count:
    raise newException(MarshalError, "the worksheet array is too large")
  var data: pointer
  if SafeArrayAccessData(sa, addr data) < 0:
    raise newException(MarshalError, "the worksheet array could not be locked")
  if count > 0 and data == nil:
    discard SafeArrayUnaccessData(sa)
    raise newException(MarshalError, "the worksheet array could not be locked")
  result = sa
  dest.data = data
  dest.vt = vt
  dest.rows = rows
  dest.cols = cols
  dest.rank = dims
  dest.elemSize = size
  dest.variantElems = vt == VT_VARIANT

proc acceptScalar(found: Resolved, dest: var Borrow) =
  if hasByRef(found.vt) or isArrayTag(found.vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  if found.vt == VT_DISPATCH or found.vt == VT_UNKNOWN:
    raise newException(MarshalError, "a worksheet value cannot be an object")
  if not scalarSupported(found.vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  if found.vt == VT_ERROR:
    let code =
      if found.form == fRaw:
        cast[ptr int32](found.p)[]
      else:
        cast[ptr VARIANT](found.p)[].scode
    if code == DISP_E_PARAMNOTFOUND:
      raise newException(MarshalError, "the argument is missing")
  dest.vt = found.vt
  dest.rows = 1
  dest.cols = 1
  dest.rank = 0
  dest.elemSize = elementSize(found.vt)
  dest.variantElems = found.form != fRaw
  dest.data = found.p

proc attach(view: var Borrow, src: ptr VARIANT): ptr SAFEARRAY =
  # Fills the view; returns the array it locked, or nil. Unlocks before any raise.
  result = nil
  if src == nil:
    raise newException(MarshalError, "missing worksheet value")
  let found = resolveByRef(src)
  if found.form == fArray:
    result = lockArray(found, view)
  else:
    acceptScalar(found, view)

proc release(locked: ptr SAFEARRAY, report: bool) =
  # A failed unlock fails the read, unless the read has already failed for another reason.
  if locked != nil and SafeArrayUnaccessData(locked) < 0 and report:
    raise newException(MarshalError, "the worksheet array could not be unlocked")

template withBorrow*(src: ptr VARIANT, name, body: untyped) =
  ## Borrows the Variant VBA passed by reference and runs `body` with `name`
  ## as a `var Borrow` view of it. A scalar, a one-dimensional array or a
  ## two-dimensional array of Variants or of a typed element is accepted,
  ## including any lower bound. A dynamic array that was never dimensioned has
  ## no elements. An object, an unknown type, more than two dimensions or a
  ## missing optional argument raises `MarshalError` before `body` runs. Copying,
  ## moving or returning the view is a compile error. `addr`, `swap`, a
  ## `{.cursor.}` variable and a closure are not prevented and leave a dangling
  ## view. The array is unlocked in every case. When Windows reports that the unlock
  ## failed after `body` ran to its end, `MarshalError` is raised; after a raise, `return`
  ## or `break` in `body` it is not. The view's name is undeclared after this statement.
  ##
  ## .. code-block:: nim
  ##   withBorrow(arg, view):
  ##     total = read[seq[seq[float64]]](view)
  # One try is the scope: break and return leave the caller, and the view
  # is undeclared after this statement. locked is set before the body, so a
  # raise from attach leaves it nil (Nim #26725).
  var locked: ptr SAFEARRAY = nil
  var finished = false
  try:
    var viewStorage = default(Borrow)
    locked = attach(viewStorage, src)
    # Reached through a pointer, the view is never a local's last read, so
    # every copy or move of it out of the statement is a compile error.
    let viewAddr = addr viewStorage
    template name(): var Borrow {.used.} =
      viewAddr[]

    body
    finished = true
  finally:
    release(locked, finished)

proc openVariant(start: ptr VARIANT, where: CellLocation): Elem =
  if start == nil:
    raise newException(MarshalError, located(where) & " is missing")
  var cur = start
  var hops = 0
  while cur != nil and hasByRef(cur[].vt) and not isArrayTag(cur[].vt) and
      baseType(cur[].vt) == VT_VARIANT:
    cur = cur[].pvarVal
    inc hops
    if hops > 8:
      raise newException(MarshalError, located(where) & " is missing")
  if cur == nil:
    raise newException(MarshalError, located(where) & " is missing")
  let vt = cur[].vt
  if isArrayTag(vt):
    raise
      newException(MarshalError, located(where) & " holds an array, expected a cell")
  if hasByRef(vt):
    if cur[].byref == nil:
      raise newException(MarshalError, located(where) & " is missing")
    return Elem(raw: true, vt: baseType(vt), p: cur[].byref)
  result = Elem(raw: false, vt: vt, p: cast[pointer](cur))

proc openElem(view: Borrow, row, col: int): Elem =
  let where = location(view, row, col)
  if row < 0 or col < 0 or row >= view.rows or col >= view.cols:
    raise newException(MarshalError, located(where) & " is outside the worksheet value")
  if view.rank == 0:
    if view.variantElems:
      return openVariant(cast[ptr VARIANT](view.data), where)
    return Elem(raw: true, vt: view.vt, p: view.data)
  let index = col * view.rows + row
  let slot = cast[uint](view.data) + uint(index) * uint(view.elemSize)
  if view.variantElems:
    return openVariant(cast[ptr VARIANT](slot), where)
  result = Elem(raw: true, vt: view.vt, p: cast[pointer](slot))

proc i8Of(e: Elem): int8 =
  if e.raw:
    cast[int8](cast[ptr uint8](e.p)[])
  else:
    cast[int8](cast[ptr VARIANT](e.p)[].cVal)

proc u8Of(e: Elem): uint8 =
  if e.raw: cast[ptr uint8](e.p)[] else: cast[ptr VARIANT](e.p)[].bVal

proc i16Of(e: Elem): int16 =
  if e.raw: cast[ptr int16](e.p)[] else: cast[ptr VARIANT](e.p)[].iVal

proc u16Of(e: Elem): uint16 =
  if e.raw: cast[ptr uint16](e.p)[] else: cast[ptr VARIANT](e.p)[].uiVal

proc i32Of(e: Elem): int32 =
  if e.raw: cast[ptr int32](e.p)[] else: cast[ptr VARIANT](e.p)[].lVal

proc u32Of(e: Elem): uint32 =
  if e.raw:
    cast[ptr uint32](e.p)[]
  else:
    cast[uint32](cast[ptr VARIANT](e.p)[].ulVal)

proc i64Of(e: Elem): int64 =
  if e.raw: cast[ptr int64](e.p)[] else: cast[ptr VARIANT](e.p)[].llVal

proc f32Of(e: Elem): float32 =
  if e.raw: cast[ptr float32](e.p)[] else: cast[ptr VARIANT](e.p)[].fltVal

proc f64Of(e: Elem): float64 =
  if e.raw: cast[ptr float64](e.p)[] else: cast[ptr VARIANT](e.p)[].dblVal

proc boolOf(e: Elem): int16 =
  if e.raw: cast[ptr int16](e.p)[] else: cast[ptr VARIANT](e.p)[].boolVal

proc bstrOf(e: Elem): BSTR =
  if e.raw: cast[ptr BSTR](e.p)[] else: cast[ptr VARIANT](e.p)[].bstrVal

proc scodeOf(e: Elem): int32 =
  if e.raw: cast[ptr int32](e.p)[] else: cast[ptr VARIANT](e.p)[].scode

proc isMissing(e: Elem): bool =
  e.vt == VT_ERROR and scodeOf(e) == DISP_E_PARAMNOTFOUND

proc kindName(e: Elem): string =
  if isMissing(e):
    "a missing argument"
  else:
    kindName(e.vt)

proc asNumber(e: Elem, where: CellLocation): Num =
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
    refuse(where, kindName(e), "a number")

proc numberAt*(view: var Borrow, row, col: int): float64 =
  ## Returns the cell as a float64. Dates and currency count as numbers.
  ## Empty, text, a Boolean, an error, Null, a Decimal and a missing argument
  ## fail. A scalar says "the value"; a cell is named with one-based
  ## coordinates. An integer wider than the exact float64 range is rounded.
  ## A Double that is NaN or infinite is returned as it is.
  let e = openElem(view, row, col)
  result = asNumber(e, location(view, row, col)).f

proc integerAt(view: var Borrow, row, col: int, lo, hi: int64, what: string): int64 =
  let where = location(view, row, col)
  let e = openElem(view, row, col)
  let n = asNumber(e, where)
  if n.exact:
    if n.i < lo or n.i > hi:
      refuseInteger(where, what)
    return n.i
  if n.f != n.f or n.f < -ExactIntLimit or n.f > ExactIntLimit:
    # Beyond 2^53 a Double may already be rounded from the value it stood for.
    if n.f >= lo.float64 and n.f < hi.float64:
      raise newException(
        MarshalError, located(where) & " holds a number too large to convert exactly"
      )
    refuseInteger(where, what)
  let i = int64(n.f)
  if i.float64 != n.f or i < lo or i > hi:
    refuseInteger(where, what)
  result = i

type Units = ptr UncheckedArray[uint16]

proc putUtf8(chars: var openArray[char], at: var int, cp: uint32) {.inline.} =
  if cp < 0x80:
    chars[at] = char(cp)
    inc at
  elif cp < 0x800:
    chars[at] = char(0xC0 or (cp shr 6))
    chars[at + 1] = char(0x80 or (cp and 0x3F))
    at += 2
  elif cp < 0x10000:
    chars[at] = char(0xE0 or (cp shr 12))
    chars[at + 1] = char(0x80 or ((cp shr 6) and 0x3F))
    chars[at + 2] = char(0x80 or (cp and 0x3F))
    at += 3
  else:
    chars[at] = char(0xF0 or (cp shr 18))
    chars[at + 1] = char(0x80 or ((cp shr 12) and 0x3F))
    chars[at + 2] = char(0x80 or ((cp shr 6) and 0x3F))
    chars[at + 3] = char(0x80 or (cp and 0x3F))
    at += 4

proc decodeUtf16*(text: BSTR, dest: var string): int =
  ## The library's one UTF-16 to UTF-8 conversion: the text of `text`, whose length prefix
  ## gives its size (embedded NULs are kept), strictly into `dest`. Returns 0, -1 when the
  ## byte length is odd, or the 1-based position of the first unpaired surrogate; `dest`
  ## then contains the decoded prefix. A null BSTR is "".
  dest = ""
  let bytes = cast[uint32](SysStringByteLen(text))
  if bytes == 0:
    return 0
  if bytes mod 2 != 0:
    return -1
  let n = int(bytes div 2)
  let units = cast[Units](text)
  # Each pair takes four bytes but contributes six to this upper bound. A BSTR near
  # the 32-bit byte-length limit can need more than 2^32 UTF-8 bytes.
  var size = uint64(n)
  for i in 0 ..< n:
    let u = units[i]
    size += uint64(ord(u >= 0x80)) + uint64(ord(u >= 0x800))
  dest = newStringUninit(int(size))
  if size == uint64(n):
    let chars = cast[ptr UncheckedArray[char]](addr dest[0])
    for i in 0 ..< n:
      chars[i] = cast[char](units[i])
    return 0

  var i = 0
  var written = 0
  result = 0
  while i < n:
    let u = uint32(units[i])
    if u in 0xD800'u32 .. 0xDBFF'u32 and i + 1 < n and
        uint32(units[i + 1]) in 0xDC00'u32 .. 0xDFFF'u32:
      dest.putUtf8(
        written, 0x10000'u32 + ((u - 0xD800) shl 10) + (uint32(units[i + 1]) - 0xDC00)
      )
      i += 2
    elif u in 0xD800'u32 .. 0xDFFF'u32:
      result = i + 1
      break
    else:
      dest.putUtf8(written, u)
      inc i
  dest.setLen(written)

proc nextCodePoint(s: string, i: var int): int32 =
  ## Decodes a non-ASCII UTF-8 sequence at `i` and moves past it. An invalid sequence
  ## gives -1 and moves one byte.
  let b0 = uint32(s[i])
  var need = 0
  var cp, least: uint32
  if b0 in 0xC2'u32 .. 0xDF'u32:
    (need, cp, least) = (1, b0 and 0x1F, 0x80'u32)
  elif b0 in 0xE0'u32 .. 0xEF'u32:
    (need, cp, least) = (2, b0 and 0x0F, 0x800'u32)
  elif b0 in 0xF0'u32 .. 0xF4'u32:
    (need, cp, least) = (3, b0 and 0x07, 0x10000'u32)
  else:
    inc i
    return -1
  if i + need >= s.len:
    inc i
    return -1
  for k in 1 .. need:
    let b = uint32(s[i + k])
    if (b and 0xC0) != 0x80:
      inc i
      return -1
    cp = (cp shl 6) or (b and 0x3F)
  if cp < least or cp > 0x10FFFF or cp in 0xD800'u32 .. 0xDFFF'u32:
    inc i
    return -1
  i += need + 1
  int32(cp)

proc toBstr*(s: string, strict: bool): BSTR {.raises: [ValueError].} =
  ## Converts `s` to UTF-16 in a fresh BSTR of the exact length, keeping embedded NULs.
  ## Counts and checks the whole text before allocating. In strict mode, invalid UTF-8
  ## raises `ValueError` naming the 1-based start of the first malformed sequence.
  ## In lenient mode, each rejected byte becomes U+FFFD. Returns nil when allocation fails.
  # The ASCII prefix takes one UTF-16 unit per byte.
  var ascii = 0
  while ascii < s.len:
    if s[ascii] >= '\x80':
      break
    inc ascii

  var n = ascii
  var i = ascii
  while i < s.len:
    if s[i] < '\x80':
      inc i
      inc n
    else:
      let at = i
      let cp = nextCodePoint(s, i)
      if cp < 0 and strict:
        raise newException(
          ValueError, "the result is not valid UTF-8 text (byte " & $(at + 1) & ")"
        )
      n += (if cp >= 0x10000: 2 else: 1)

  result = SysAllocStringLen(nil, UINT(n))
  if pointer(result) == nil:
    return
  let units = cast[Units](result)
  for k in 0 ..< ascii:
    units[k] = uint16(s[k])
  var j = ascii
  i = ascii
  while i < s.len:
    if s[i] < '\x80':
      units[j] = uint16(s[i])
      inc i
      inc j
    else:
      let cp = nextCodePoint(s, i)
      if cp < 0:
        units[j] = 0xFFFD
        inc j
      elif cp >= 0x10000:
        let v = uint32(cp) - 0x10000
        units[j] = uint16(0xD800'u32 + (v shr 10))
        units[j + 1] = uint16(0xDC00'u32 + (v and 0x3FF))
        j += 2
      else:
        units[j] = uint16(cp)
        inc j

proc readText(text: BSTR, where: CellLocation): string =
  let fault = decodeUtf16(text, result)
  if fault == -1:
    raise
      newException(MarshalError, located(where) & " holds text with a broken length")
  if fault > 0:
    raise newException(
      MarshalError, located(where) & " holds text that is not valid Unicode"
    )

proc textAt*(view: var Borrow, row, col: int): string =
  ## Returns the cell's text as UTF-8. Only a string cell is accepted.
  ## Embedded NUL bytes are kept. Invalid UTF-16 is an error. A null string is empty.
  let where = location(view, row, col)
  let e = openElem(view, row, col)
  if e.vt != VT_BSTR:
    refuse(where, kindName(e), "text")
  result = readText(bstrOf(e), where)

proc boolAt*(view: var Borrow, row, col: int): bool =
  ## Returns the cell's Boolean. Only a Boolean cell is accepted.
  ## Any non-zero Boolean is true.
  let e = openElem(view, row, col)
  if e.vt != VT_BOOL:
    refuse(location(view, row, col), kindName(e), "a Boolean")
  result = boolOf(e) != VARIANT_FALSE

const cellExpected = "a number, text, a Boolean, an error or Empty"

proc cellAt*(view: var Borrow, row, col: int): Cell =
  ## Returns the cell, keeping Empty and the error code exact.
  ## Dates and currency are numbers. Text keeps embedded NUL bytes.
  ## Null, a Decimal, an object and a missing argument fail, and the message
  ## says what a cell may hold. A scalar says "the value".
  let where = location(view, row, col)
  let e = openElem(view, row, col)
  case e.vt
  of VT_EMPTY:
    result = emptyCell()
  of VT_BOOL:
    result = booleanCell(boolOf(e) != VARIANT_FALSE)
  of VT_ERROR:
    if isMissing(e):
      refuse(where, "a missing argument", cellExpected)
    result = errorCell(scodeOf(e))
  of VT_BSTR:
    result = Cell(kind: ckString, text: readText(bstrOf(e), where))
  of VT_DISPATCH, VT_UNKNOWN:
    refuse(where, "an object", cellExpected)
  of VT_I1, VT_UI1, VT_I2, VT_UI2, VT_I4, VT_UI4, VT_I8, VT_INT, VT_UINT, VT_R4, VT_R8,
      VT_DATE, VT_CY:
    result = numberCell(asNumber(e, where).f)
  else:
    refuse(where, kindName(e), cellExpected)

proc load[E](view: var Borrow, row, col: int): E =
  when E is Cell:
    result = cellAt(view, row, col)
  elif E is string:
    result = textAt(view, row, col)
  elif E is bool:
    result = boolAt(view, row, col)
  elif E is float64:
    result = numberAt(view, row, col)
  elif E is float32:
    let n = numberAt(view, row, col)
    let where = location(view, row, col)
    if n != n or n == Inf or n == NegInf:
      raise newException(
        MarshalError, located(where) & " holds a number that is not a 32-bit number"
      )
    result = float32(n)
    if result != result or result == Inf or result == -Inf:
      raise newException(
        MarshalError, located(where) & " holds a number that is not a 32-bit number"
      )
  elif E is int16:
    result = int16(
      integerAt(view, row, col, low(int16).int64, high(int16).int64, "a 16-bit integer")
    )
  elif E is int32:
    result = int32(
      integerAt(view, row, col, low(int32).int64, high(int32).int64, "a 32-bit integer")
    )
  elif E is int64 or E is int:
    result = E(integerAt(view, row, col, low(int64), high(int64), "a 64-bit integer"))
  elif E is uint8:
    result = uint8(integerAt(view, row, col, 0, 255, "a byte"))
  else:
    {.error: "unsupported worksheet element".}

proc counted(n: int, noun: string): string =
  $n & " " & noun & (if n == 1: "" else: "s")

proc shapeName(view: Borrow): string =
  counted(view.rows, "row") & " and " & counted(view.cols, "column")

proc vectorLen(view: Borrow): int =
  if view.rows == 0 or view.cols == 0:
    return 0
  if view.rank == 0 or view.rows == 1:
    return view.cols
  if view.cols == 1:
    return view.rows
  raise newException(
    MarshalError, "expected one row or one column, found " & shapeName(view)
  )

proc vectorAt(view: Borrow, index: int): tuple[row, col: int] =
  if view.rows == 1:
    (0, index)
  else:
    (index, 0)

proc readVector[E](view: var Borrow): seq[E] =
  let n = vectorLen(view)
  result = newSeq[E](n)
  for i in 0 ..< n:
    let spot = vectorAt(view, i)
    result[i] = load[E](view, spot.row, spot.col)

proc readTable[E](view: var Borrow): seq[seq[E]] =
  # Rows outer, columns inner: each output row is filled once, in order.
  # An empty one-dimensional array is zero rows, not one row of no columns.
  let rows = if view.rank == 1 and view.cols == 0: 0 else: view.rows
  let cols = view.cols
  result = newSeq[seq[E]](rows)
  when E is float64:
    if view.rank >= 1 and not view.variantElems and view.vt == VT_R8:
      let slots = cast[ptr UncheckedArray[float64]](view.data)
      for r in 0 ..< rows:
        var line = newSeqUninit[float64](cols)
        for c in 0 ..< cols:
          line[c] = slots[c * rows + r]
        result[r] = line
      return
    if view.rank >= 1 and view.variantElems:
      let step = uint(view.elemSize)
      let origin = cast[uint](view.data)
      for r in 0 ..< rows:
        var line = newSeqUninit[float64](cols)
        for c in 0 ..< cols:
          let p = cast[ptr VARIANT](origin + uint(c * rows + r) * step)
          if p[].vt == VT_R8:
            line[c] = p[].dblVal
          else:
            line[c] = numberAt(view, r, c)
        result[r] = line
      return
  for r in 0 ..< rows:
    var line = newSeq[E](cols)
    for c in 0 ..< cols:
      line[c] = load[E](view, r, c)
    result[r] = line

proc readScalar[E](view: var Borrow): E =
  if view.rows != 1 or view.cols != 1:
    let found =
      if view.rows == 0 or view.cols == 0:
        "none"
      else:
        shapeName(view)
    raise newException(MarshalError, "expected one value, found " & found)
  result = load[E](view, 0, 0)

template readAs(view: var Borrow, T: typedesc): untyped =
  when T is int16:
    readScalar[int16](view)
  elif T is int32:
    readScalar[int32](view)
  elif T is int64:
    readScalar[int64](view)
  elif T is int:
    readScalar[int](view)
  elif T is uint8:
    readScalar[uint8](view)
  elif T is float32:
    readScalar[float32](view)
  elif T is float64:
    readScalar[float64](view)
  elif T is bool:
    readScalar[bool](view)
  elif T is string:
    readScalar[string](view)
  elif T is Cell:
    readScalar[Cell](view)
  elif T is seq[int16]:
    readVector[int16](view)
  elif T is seq[int32]:
    readVector[int32](view)
  elif T is seq[int64]:
    readVector[int64](view)
  elif T is seq[int]:
    readVector[int](view)
  elif T is seq[uint8]:
    readVector[uint8](view)
  elif T is seq[float32]:
    readVector[float32](view)
  elif T is seq[float64]:
    readVector[float64](view)
  elif T is seq[bool]:
    readVector[bool](view)
  elif T is seq[string]:
    readVector[string](view)
  elif T is seq[Cell]:
    readVector[Cell](view)
  elif T is seq[seq[int16]]:
    readTable[int16](view)
  elif T is seq[seq[int32]]:
    readTable[int32](view)
  elif T is seq[seq[int64]]:
    readTable[int64](view)
  elif T is seq[seq[int]]:
    readTable[int](view)
  elif T is seq[seq[uint8]]:
    readTable[uint8](view)
  elif T is seq[seq[float32]]:
    readTable[float32](view)
  elif T is seq[seq[float64]]:
    readTable[float64](view)
  elif T is seq[seq[bool]]:
    readTable[bool](view)
  elif T is seq[seq[string]]:
    readTable[string](view)
  elif T is seq[seq[Cell]]:
    readTable[Cell](view)
  else:
    {.
      error:
        "read supports int16, int32, int64, int, uint8, float32, float64, bool, " &
        "string, Cell and sequences of those"
    .}

proc read*[T](view: var Borrow): T =
  ## Reads the borrowed value as `T`.
  ## `T` is `int16`, `int32`, `int64`, `int`, `uint8`, `float32`, `float64`,
  ## `bool`, `string`, `Cell`, a `seq` of one of those, or a `seq` of such a
  ## `seq`. Call it as `read[seq[float64]](view)`. A sequence takes a one-dimensional
  ## array, one row, one column or one value. A sequence of sequences takes a
  ## two-dimensional array, a one-dimensional array as one row, or one value.
  ## An empty one-dimensional array read as a table has zero rows. An array
  ## with no elements is an empty sequence; one never dimensioned is a sequence
  ## of zero rows. A scalar takes one value or a 1 x 1 array.
  ## Integer targets reject a non-integral or out-of-range number and name the
  ## cell; `int64` and `int` also reject a Double beyond 2^53, which may be
  ## rounded.
  ## A `float64`, or a `seq` of them, takes a Double as it is, NaN and the
  ## infinities included; `float32` and the integer targets refuse them.
  result = readAs(view, T)

proc read*[T](src: ptr VARIANT): T =
  ## Reads the Variant VBA passed by reference as `T`, then unlocks it.
  ## This is the one door a generated stub uses to read an argument. `T` is
  ## the same as for `read[T](view)`. The array is unlocked after the read,
  ## including when the read is rejected.
  withBorrow(src, view):
    result = read[T](view)

proc textFault(row, col: int, located: bool): string =
  if located:
    place(row, col) & " holds text that is not valid UTF-8"
  else:
    "text is not valid UTF-8"

proc putText(dest: ptr VARIANT, text: string, row, col: int, located: bool) =
  if text.len > high(int32).int:
    let msg =
      if located:
        place(row, col) & " holds text that is too long"
      else:
        "text is too long"
    raise newException(MarshalError, msg)
  var owned: BSTR
  try:
    owned = toBstr(text, strict = true)
  except ValueError:
    raise newException(MarshalError, textFault(row, col, located))
  if pointer(owned) == nil:
    raise newException(MarshalError, "the result could not be allocated")
  dest[].vt = VT_BSTR
  dest[].bstrVal = owned

proc putCell(dest: ptr VARIANT, cell: Cell, row, col: int, located: bool) =
  case cell.kind
  of ckEmpty:
    dest[].vt = VT_EMPTY
  of ckNumber:
    dest[].vt = VT_R8
    dest[].dblVal = cell.number
  of ckBoolean:
    dest[].vt = VT_BOOL
    dest[].boolVal = if cell.boolean: VARIANT_TRUE else: VARIANT_FALSE
  of ckError:
    dest[].vt = VT_ERROR
    dest[].scode = cell.errorCode
  of ckString:
    putText(dest, cell.text, row, col, located)

proc fitsDouble(i: int64): bool {.inline.} =
  # From 2^63 - 512 up, `i` rounds to 2^63, which no int64 holds: converting
  # that back is undefined, so it is refused before the conversion.
  let f = float64(i)
  f < 9.223372036854775808e18 and int64(f) == i

proc refuseInexact(i: int64, row, col: int) =
  if not fitsDouble(i):
    raise newException(
      MarshalError, place(row, col) & " holds an integer a double cannot store exactly"
    )

proc columnCount[E](rows: seq[seq[E]]): int =
  if rows.len == 0:
    return 0
  result = rows[0].len
  for r in 1 ..< rows.len:
    if rows[r].len != result:
      raise newException(
        MarshalError,
        "row " & $(r + 1) & " has " & $rows[r].len & " columns, expected " & $result,
      )

proc freshArray(elem: VARTYPE, rank, rows, cols: int): ptr SAFEARRAY =
  if rows < 0 or cols < 0 or rows > high(int32).int or cols > high(int32).int:
    raise newException(MarshalError, "the result could not be allocated")
  var bounds: array[2, SAFEARRAYBOUND]
  if rank == 1:
    bounds[0] = SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1)
    result = SafeArrayCreate(elem, 1, addr bounds[0])
  else:
    bounds[0] = SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: 1)
    bounds[1] = SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1)
    result = SafeArrayCreate(elem, 2, addr bounds[0])
  if result == nil:
    raise newException(MarshalError, "the result could not be allocated")

proc attachArray(dest: ptr VARIANT, elem: VARTYPE, sa: ptr SAFEARRAY) =
  dest[].vt = VT_ARRAY or elem
  dest[].parray = sa

# Resolve winim's setters here for generic callers on Nim 2.2.0.
proc putScalar(dest: ptr VARIANT, value: int16) {.inline.} =
  dest[].vt = VT_I2
  dest[].iVal = value

proc putScalar(dest: ptr VARIANT, value: int32) {.inline.} =
  dest[].vt = VT_I4
  dest[].lVal = value

proc putScalar(dest: ptr VARIANT, value: int64) {.inline.} =
  dest[].vt = VT_I8
  dest[].llVal = value

proc putScalar(dest: ptr VARIANT, value: uint8) {.inline.} =
  dest[].vt = VT_UI1
  dest[].bVal = value

proc putScalar(dest: ptr VARIANT, value: float32) {.inline.} =
  dest[].vt = VT_R4
  dest[].fltVal = value

proc putScalar(dest: ptr VARIANT, value: float64) {.inline.} =
  dest[].vt = VT_R8
  dest[].dblVal = value

proc putScalar(dest: ptr VARIANT, value: bool) {.inline.} =
  dest[].vt = VT_BOOL
  dest[].boolVal = if value: VARIANT_TRUE else: VARIANT_FALSE

proc putElem[E](slot: ptr VARIANT, value: E, row, col: int) =
  when E is bool:
    putScalar(slot, value)
  elif E is string:
    putText(slot, value, row, col, true)
  elif E is Cell:
    putCell(slot, value, row, col, true)
  else:
    {.error: "a variant array holds bool, string or Cell".}

template elemTagOf(E: typedesc): VARTYPE =
  when E is bool or E is string or E is Cell:
    VT_VARIANT
  elif E is int16 or E is int32 or E is int64 or E is int or E is uint8 or E is float32 or
      E is float64:
    VT_R8
  else:
    {.
      error:
        "write supports int16, int32, int64, int, uint8, float32, float64, bool, string, Cell and sequences of those"
    .}

proc lockData(sa: ptr SAFEARRAY): pointer =
  if SafeArrayAccessData(sa, addr result) < 0 or result == nil:
    raise newException(MarshalError, "the result could not be allocated")

proc unlockData(sa: ptr SAFEARRAY, report: bool) =
  # A result handed over still locked could never be freed: a failed unlock fails the write,
  # unless the write has already failed for another reason.
  if SafeArrayUnaccessData(sa) < 0 and report:
    raise newException(MarshalError, "the result could not be unlocked")

proc emitVector[E](dest: ptr VARIANT, values: seq[E]) =
  when E is int64 or E is int:
    for c in 0 ..< values.len:
      refuseInexact(int64(values[c]), 0, c)
  const elem = elemTagOf(E)
  let n = values.len
  let sa = freshArray(elem, 1, 1, n)
  attachArray(dest, elem, sa)
  if n == 0:
    return
  let data = lockData(sa)
  var filled = false
  try:
    when E is bool or E is string or E is Cell:
      let slots = cast[ptr UncheckedArray[VARIANT]](data)
      for c in 0 ..< n:
        putElem(addr slots[c], values[c], 0, c)
    else:
      let nums = cast[ptr UncheckedArray[float64]](data)
      for c in 0 ..< n:
        nums[c] = float64(values[c])
    filled = true
  finally:
    unlockData(sa, filled)

proc emitTable[E](dest: ptr VARIANT, rows: seq[seq[E]]) =
  let cols = columnCount(rows)
  when E is int64 or E is int:
    for r in 0 ..< rows.len:
      for c in 0 ..< cols:
        refuseInexact(int64(rows[r][c]), r, c)
  const elem = elemTagOf(E)
  let n = rows.len
  let sa = freshArray(elem, 2, n, cols)
  attachArray(dest, elem, sa)
  if n == 0 or cols == 0:
    return
  let data = lockData(sa)
  # Rows outer: each row is read once, in order, and its cells go to `cols`
  # sequential streams of the column-major array, one per column.
  var filled = false
  try:
    when E is bool or E is string or E is Cell:
      let slots = cast[ptr UncheckedArray[VARIANT]](data)
      for r in 0 ..< n:
        var at = r
        for c in 0 ..< cols:
          putElem(addr slots[at], rows[r][c], r, c)
          at += n
    else:
      let nums = cast[ptr UncheckedArray[float64]](data)
      for r in 0 ..< n:
        var at = r
        for value in rows[r]:
          nums[at] = float64(value)
          at += n
    filled = true
  finally:
    unlockData(sa, filled)

proc emit[T](dest: ptr VARIANT, value: T) =
  when T is int64 or T is int:
    putScalar(dest, int64(value))
  elif T is int16 or T is int32 or T is uint8 or T is float32 or T is float64 or
      T is bool:
    putScalar(dest, value)
  elif T is string:
    putText(dest, value, 0, 0, false)
  elif T is Cell:
    putCell(dest, value, 0, 0, false)
  elif T is seq[int16]:
    emitVector(dest, value)
  elif T is seq[int32]:
    emitVector(dest, value)
  elif T is seq[int64]:
    emitVector(dest, value)
  elif T is seq[int]:
    emitVector(dest, value)
  elif T is seq[uint8]:
    emitVector(dest, value)
  elif T is seq[float32]:
    emitVector(dest, value)
  elif T is seq[float64]:
    emitVector(dest, value)
  elif T is seq[bool]:
    emitVector(dest, value)
  elif T is seq[string]:
    emitVector(dest, value)
  elif T is seq[Cell]:
    emitVector(dest, value)
  elif T is seq[seq[int16]]:
    emitTable(dest, value)
  elif T is seq[seq[int32]]:
    emitTable(dest, value)
  elif T is seq[seq[int64]]:
    emitTable(dest, value)
  elif T is seq[seq[int]]:
    emitTable(dest, value)
  elif T is seq[seq[uint8]]:
    emitTable(dest, value)
  elif T is seq[seq[float32]]:
    emitTable(dest, value)
  elif T is seq[seq[float64]]:
    emitTable(dest, value)
  elif T is seq[seq[bool]]:
    emitTable(dest, value)
  elif T is seq[seq[string]]:
    emitTable(dest, value)
  elif T is seq[seq[Cell]]:
    emitTable(dest, value)
  else:
    {.
      error:
        "write supports int16, int32, int64, int, uint8, float32, float64, bool, string, Cell and sequences of those"
    .}

proc cleanupResult(dest: ptr VARIANT, original: var array[sizeof(VARIANT), byte]) =
  discard VariantClear(dest)
  copyMem(dest, addr original[0], sizeof(VARIANT))

proc write*[T](dest: ptr VARIANT, value: T) =
  ## Writes `value` into an empty result Variant.
  ## `T` is `int16`, `int32`, `int64`, `int`, `uint8`, `float32`, `float64`,
  ## `bool`, `string`, `Cell`, a `seq` of one of those, or a `seq` of such a
  ## `seq`. A scalar uses its own VARTYPE: `bool` is `VT_BOOL` (-1 or 0), `int64`
  ## and `int` are `VT_I8`, and text is a fresh BSTR from UTF-8. A sequence is a fresh
  ## 1-based SAFEARRAY. Number elements are `VT_R8`. `bool`, `string` and
  ## `Cell` elements are `VT_VARIANT`. A `seq` is one-dimensional. A `seq` of
  ## sequences is two-dimensional, and a ragged table is an error naming the
  ## first short or long row. Zero rows are a zero-row array, not Empty. An
  ## `int64` or `int` a double cannot hold exactly is an error naming the cell.
  ## Embedded NUL bytes are kept. Invalid UTF-8 is an error. A `Cell` keeps
  ## Empty and the error code exact. Call it as `write[seq[float64]](dest, value)`.
  ## The Variant must arrive Empty. If the write fails, every BSTR and array
  ## already made is freed and the Variant is left as it arrived.
  if dest == nil:
    raise newException(MarshalError, "missing result")
  var original: array[sizeof(VARIANT), byte]
  copyMem(addr original[0], dest, sizeof(VARIANT))
  if dest[].vt != VT_EMPTY:
    raise newException(MarshalError, "the result is not empty")
  try:
    emit(dest, value)
  except CatchableError:
    cleanupResult(dest, original)
    raise

const
  ExcelValueError* = 0x800A07DF'i32 ## `CVErr(xlErrValue)`, `#VALUE!`
  ExcelNumError* = 0x800A07F4'i32 ## `CVErr(xlErrNum)`, `#NUM!`

proc mapAt(view: var Borrow, row, col: int): Cell {.inline.} =
  # The common cells of a Variant array without naming the cell; the rest through cellAt.
  if view.rank >= 1 and view.variantElems:
    let p = cast[ptr VARIANT](cast[uint](view.data) +
      uint(col * view.rows + row) * uint(view.elemSize))
    case p[].vt
    of VT_R8:
      return numberCell(p[].dblVal)
    of VT_EMPTY:
      return emptyCell()
    else:
      discard
  cellAt(view, row, col)

proc numberStep(fn: proc(x: float64): float64 {.nimcall.}, c: Cell): Cell {.inline.} =
  # Worksheet arithmetic (D4): an error passes through, a cell that is not a number is
  # #VALUE! and a result that is not finite is #NUM!, in that cell.
  var x = 0.0
  case tryNumber(c, x)
  of nfNone:
    let y = fn(x)
    if y != y or y == Inf or y == NegInf:
      result = errorCell(ExcelNumError)
    else:
      result = numberCell(y)
  of nfErrorCell:
    result = c
  else:
    result = errorCell(ExcelValueError)

proc isFinite(x: float64): bool {.inline.} =
  x == x and x != Inf and x != NegInf

proc numberSlot(
    fn: proc(x: float64): float64 {.nimcall.}, p, slot: ptr VARIANT
): bool {.inline.} =
  # A false result leaves the slot and callback to worksheet coercion.
  result = false
  if p[].vt == VT_R8:
    let x = p[].dblVal
    result = isFinite(x)
    if result:
      let y = fn(x)
      if isFinite(y):
        slot[].vt = VT_R8
        slot[].dblVal = y
      else:
        slot[].vt = VT_ERROR
        slot[].scode = ExcelNumError

template delivering(body: untyped): untyped =
  # A result that cannot be built or handed over is the call's failure (status 2), not an
  # argument's: MarshalError means an argument here.
  try:
    body
  except MarshalError as e:
    raise newException(ValueError, e.msg)

template mapInto[T](src, dest: ptr VARIANT, fn: proc(x: T): T {.nimcall.}) =
  ## Maps `src` into the empty `dest` in the same shape.
  if dest == nil:
    raise newException(MarshalError, "missing result")
  if dest[].vt != VT_EMPTY:
    raise newException(MarshalError, "the result is not empty")
  var original: array[sizeof(VARIANT), byte]
  copyMem(addr original[0], dest, sizeof(VARIANT))
  try:
    withBorrow(src, view):
      template putMapped(
          row, col, index: int, slot: ptr VARIANT, located: static[bool]
      ) =
        template atCell(body: untyped): untyped =
          try:
            body
          except Exception as e:
            when located:
              e.msg = place(row, col) & ": " & e.msg
            else:
              e.msg = "the value: " & e.msg
            raise

        when T is float64:
          let direct =
            if view.variantElems:
              let p = cast[ptr VARIANT](cast[uint](view.data) +
                uint(index) * uint(view.elemSize))
              atCell(numberSlot(fn, p, slot))
            else:
              false
        else:
          const direct = false
        if not direct:
          let c = mapAt(view, row, col)
          let made = atCell:
            when T is float64:
              numberStep(fn, c)
            else:
              fn(c)
          delivering(putCell(slot, made, row, col, located))

      if view.rank == 0:
        putMapped(0, 0, 0, dest, false)
      else:
        let rows = if view.rank == 1: 1 else: view.rows
        let cols = view.cols
        let sa = delivering(freshArray(VT_VARIANT, view.rank, rows, cols))
        attachArray(dest, VT_VARIANT, sa)
        if rows > 0 and cols > 0:
          let slots = cast[ptr UncheckedArray[VARIANT]](delivering(lockData(sa)))
          var filled = false
          try:
            for col in 0 ..< cols:
              for row in 0 ..< rows:
                let index = col * rows + row
                putMapped(row, col, index, addr slots[index], true)
            filled = true
          finally:
            delivering(unlockData(sa, filled))
  except Exception:
    cleanupResult(dest, original)
    raise

proc mapCells*(src, dest: ptr VARIANT, fn: proc(c: Cell): Cell {.nimcall.}) =
  ## Calls `fn` once per cell of the Variant VBA passed (borrowed as by `withBorrow`: a
  ## scalar, a one- or two-dimensional array of Variants or of a typed element) and writes
  ## the cells it returns into the empty result Variant `dest`, in the same shape: a
  ## scalar, or a fresh 1-based array of Variants with the same rows and columns, read
  ## and written in storage order with no copy of the input. A cell `src` cannot hold as
  ## a `Cell` raises `MarshalError` naming it (an argument error). What `fn` raises,
  ## Defects included, propagates with `row R, column C: ` (or `the value: `) put in
  ## front of its message; a returned cell that cannot be written (text that is not
  ## valid UTF-8) raises `ValueError` naming the cell, and so does a result Windows cannot
  ## allocate, lock or unlock. Either way `dest` is left as it arrived and the input is
  ## unlocked; an input whose unlock fails raises `MarshalError`.
  mapInto(src, dest, fn)

proc mapNumbers*(src, dest: ptr VARIANT, fn: proc(x: float64): float64 {.nimcall.}) =
  ## Maps with worksheet arithmetic (D4). A finite Double in a Variant slot goes
  ## straight to `fn`. Other numeric inputs follow `toNumber` (Empty 0, a Boolean 1
  ## or 0, plain decimal text).
  ## An error cell passes through unchanged; a cell that is not a number is `#VALUE!`
  ## (`ExcelValueError`) and a result that is not finite `#NUM!` (`ExcelNumError`), in
  ## that cell: neither fails the call.
  mapInto(src, dest, fn)

const typedArrayMsg =
  "a typed array cannot hold this value; declare the variable As Variant"

proc builtElement(built: VARIANT): VARTYPE =
  if not isArrayTag(built.vt):
    return VARTYPE(0)
  baseType(built.vt)

proc arrayKind(sa: ptr SAFEARRAY, tagged: VARTYPE): VARTYPE =
  var kind: VARTYPE
  if SafeArrayGetVartype(sa, addr kind) < 0:
    raise
      newException(MarshalError, "the worksheet array type does not match its contents")
  if tagged != VARTYPE(0) and tagged != kind:
    raise
      newException(MarshalError, "the worksheet array type does not match its contents")
  kind

proc refuseFixed(sa: ptr SAFEARRAY) =
  # VBA frees these arrays itself; destroying one corrupts its memory.
  const unfreeable = FADF_AUTO or FADF_STATIC or FADF_EMBEDDED or FADF_FIXEDSIZE
  if (int(sa.fFeatures) and unfreeable) != 0:
    raise newException(
      MarshalError,
      "a fixed-size array cannot be replaced; declare it without bounds or As Variant",
    )

proc refuseLocked(sa: ptr SAFEARRAY) =
  # `replace` does not know our own borrow's lock: a lock here is VBA's, or
  # a stub that calls `replace` inside the `withBorrow` block of its argument.
  if sa.cLocks > 0:
    raise newException(
      MarshalError,
      "the array is locked, by VBA or by a withBorrow " &
        "block still open; replace runs after the withBorrow block of its argument has ended",
    )

proc refuseTyped(have, need: VARTYPE) =
  if have != need:
    raise newException(MarshalError, typedArrayMsg)

proc target(dest: ptr VARIANT): ptr VARIANT =
  ## The Variant VBA passed, by-reference Variants followed.
  if dest == nil:
    raise newException(MarshalError, "missing worksheet value")
  result = dest
  var hops = 0
  while result != nil and hasByRef(result[].vt) and not isArrayTag(result[].vt) and
      baseType(result[].vt) == VT_VARIANT:
    result = result[].pvarVal
    inc hops
    if hops > 8:
      raise newException(MarshalError, "missing worksheet value")
  if result == nil:
    raise newException(MarshalError, "missing worksheet value")

proc checkTarget(cur: ptr VARIANT, built: VARIANT, readKind: bool) =
  ## Raises unless `built` can replace what `cur` holds; changes nothing. A typed array's
  ## element type is the variable's declared one; with `readKind` it is also read through
  ## Windows and must match. Without `readKind` it calls nothing of Windows.
  let vt = cur[].vt
  if isArrayTag(vt) and hasByRef(vt):
    if cur[].pparray == nil:
      raise newException(MarshalError, "missing worksheet array")
    let sa = cur[].pparray[]
    if sa == nil:
      # A dynamic array never dimensioned: only its declared type is known.
      refuseTyped(baseType(vt), builtElement(built))
    else:
      refuseFixed(sa)
      refuseLocked(sa)
      let have =
        if readKind:
          arrayKind(sa, baseType(vt))
        else:
          baseType(vt)
      refuseTyped(have, builtElement(built))
  elif hasByRef(vt):
    raise newException(MarshalError, "the worksheet value is not a supported type")
  elif vt == VT_DISPATCH or vt == VT_UNKNOWN:
    raise newException(MarshalError, "a worksheet value cannot be an object")
  elif isArrayTag(vt):
    # A plain Variant takes any new value, whatever array it holds now.
    if cur[].parray == nil:
      raise newException(MarshalError, "missing worksheet array")
    refuseFixed(cur[].parray)
    refuseLocked(cur[].parray)

proc swapIn(cur: ptr VARIANT, r: var Replacement) =
  ## Moves `r.built` into `cur` and keeps what `cur` held in `r`, which frees it when it is
  ## destroyed; `checkTarget` has passed. Makes no Windows call, so it cannot fail.
  if isArrayTag(cur[].vt) and hasByRef(cur[].vt):
    r.oldArray = cur[].pparray[]
    cur[].pparray[] = r.built.parray
  else:
    copyMem(addr r.old, cur, sizeof(VARIANT))
    copyMem(cur, addr r.built, sizeof(VARIANT))
  zeroMem(addr r.built, sizeof(VARIANT))

proc prepare*[T](dest: ptr VARIANT, value: T): Replacement =
  ## Builds `value` for the caller's Variant `dest` and checks that `dest` can take it,
  ## without changing `dest`: the first half of `replace`. `T` and the rules are those of
  ## `replace`; a refusal raises `MarshalError` here. Several write-back parameters are
  ## each prepared before the first `commit`, so a refusal of any leaves every one as it
  ## was. Call it after the `withBorrow` block of the same argument has ended.
  ##
  ## .. code-block:: nim
  ##   var first = prepare[seq[float64]](a, rowsA)
  ##   var second = prepare[seq[seq[Cell]]](b, rowsB)
  ##   commit(first)
  ##   commit(second)
  result = Replacement(dest: dest)
  write[T](addr result.built, value)
  result.ready = true
  checkTarget(target(dest), result.built, readKind = true)

proc commit*(r: var Replacement) =
  ## Moves the prepared value into the caller's Variant. The caller's old value is kept in
  ## `r` and freed when `r` is destroyed, after every write-back of the call is in: if
  ## Windows refuses to free it, it is leaked and nothing else changes. It checks the
  ## caller's Variant again first, so a change since `prepare` that the prepared value no
  ## longer fits is refused, not freed by force; when the same variable was replaced by
  ## another compatible replacement of the call, the last one committed wins. That
  ## re-check compares a typed array's declared element type with the prepared value's,
  ## and `commit` makes no Windows call: after a successful `prepare` it fails only for a
  ## second `commit` of the same replacement, which is refused, and for a variable the
  ## prepared value no longer fits.
  if not r.ready:
    raise newException(MarshalError, "the replacement was already committed")
  let cur = target(r.dest)
  checkTarget(cur, r.built, readKind = false)
  swapIn(cur, r)
  r.ready = false

proc replace*[T](dest: ptr VARIANT, value: T) =
  ## Replaces the caller's Variant with `value` after the replacement is built.
  ## `T` is the same closed list as `write`. A by-reference Variant is followed.
  ## The new value is built completely first. Only then is the new one moved in
  ## and the caller's old value freed. A failure before that swap leaves the
  ## caller's Variant, its array pointer and its bytes unchanged. A plain
  ## Variant, direct or by reference, takes any new value, whatever array or
  ## value it holds. A typed VBA array (`VT_BYREF or VT_ARRAY or VT_R8`, from
  ## `Dim a() As Double`) is replaced only when the new value is an array of
  ## the same element type. Otherwise the error says to declare the variable
  ## `As Variant`. A dynamic typed array that was never dimensioned takes an
  ## array of its own element type. An array VBA frees itself (fixed-size,
  ## static, embedded or automatic, as from `Dim a(1 To 3) As Double`) is an
  ## error and is left untouched, on either path. A locked array is an error
  ## and is not freed.
  ##
  ## Call `replace` after the `withBorrow` block of the same argument has
  ## ended: read a copy inside the block, change it, then replace. Inside the
  ## block the borrowed array is locked, and `replace` refuses it with a
  ## message saying so. Call it as `replace[seq[float64]](dest, value)`.
  ##
  ## .. code-block:: nim
  ##   var rows: seq[seq[float64]] = @[]
  ##   withBorrow(arg, view):
  ##     rows = read[seq[seq[float64]]](view)
  ##   rows.add @[0.0, 0.0]
  ##   replace[seq[seq[float64]]](arg, rows)
  var r = prepare[T](dest, value)
  commit(r)
