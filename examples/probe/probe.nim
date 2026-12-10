## Windows x64 probe DLL for one Excel sitting.
##
## Every export has the stub shape ``int32 name(args..., result: ptr VARIANT)``
## and is ``stdcall``. Return 0 when ``result`` holds the value. Return 1 when
## an argument is unusable, or 2 from ``probeFail``, and then ``result`` holds
## a message if it is not nil. The Nim runtime starts on the first call.
## ``probeMissingExport`` is intentionally not exported.
##
## The same source gives two more DLLs. A 32-bit build exists so that 64-bit
## Excel can refuse to load it. With ``-d:probeNext`` ``probePing`` answers
## ``pong-next``, so a DLL swapped on disk can be told from the first one.

when not (defined(windows) and (defined(amd64) or defined(i386))):
  {.error: "examples/probe/probe.nim is a Windows probe DLL".}

import winim/inc/[objbase, windef]
import std/[math, strutils]

proc NimMain() {.cdecl, importc, raises: [].}

const
  StatusOk = 0'i32
  StatusBad = 1'i32
  StatusFail = 2'i32
  MaxGrid = 64'i32
  MaxEcho = 300_000'i64 * 128'i64
  # J, o-umlaut, r, g, NUL, rocket surrogate pair, X.
  TextOutUnits = [0x004A'u16, 0x00F6, 0x0072, 0x0067, 0x0000, 0xD83D, 0xDE80, 0x0058]
  Int64Probe = 9223372036854775807'i64
  PingText = when defined(probeNext): "pong-next" else: "pong"

var runtimeReady = false

proc ensureRuntime() {.raises: [].} =
  if not runtimeReady:
    NimMain()
    runtimeReady = true

proc writeUnits(dest: ptr VARIANT, units: openArray[uint16]) =
  discard VariantClear(dest)
  dest[].vt = VT_BSTR
  if units.len == 0:
    dest[].bstrVal = SysAllocStringLen(nil, 0)
  else:
    dest[].bstrVal = SysAllocStringLen(cast[ptr OLECHAR](addr units[0]), UINT(units.len))
  if cast[pointer](dest[].bstrVal) == nil:
    dest[].vt = VT_EMPTY
    raise newException(ValueError, "SysAllocStringLen failed")

proc writeAscii(dest: ptr VARIANT, text: string) =
  let n = min(text.len, 4000)
  var units = newSeq[uint16](n)
  for i in 0..<n:
    units[i] = uint16(ord(text[i]))
  writeUnits(dest, units)

template exportBody(name: static string, dest: ptr VARIANT, body: untyped): int32 =
  try:
    ensureRuntime()
    body
  except CatchableError as e:
    try:
      if dest != nil:
        writeAscii(dest, name & ": " & e.msg)
    except CatchableError:
      discard
    StatusBad

proc showFloat(x: float64): string =
  let kind = classify(x)
  if kind == fcNan: return "NaN"
  if kind == fcInf: return "+Inf"
  if kind == fcNegInf: return "-Inf"
  result = formatFloat(x, ffDecimal, 16)
  if '.' in result:
    while result.len > 0 and result[^1] == '0':
      result.setLen(result.len - 1)
    if result.len > 0 and result[^1] == '.':
      result.setLen(result.len - 1)
  if result.len == 0: result = "0"

proc hex4(v: uint16): string = "0x" & toHex(int(v), 4)

proc baseName(vt: uint16): string =
  case vt and 0x0FFFu16
  of 0: "VT_EMPTY"
  of 1: "VT_NULL"
  of 2: "VT_I2"
  of 3: "VT_I4"
  of 4: "VT_R4"
  of 5: "VT_R8"
  of 6: "VT_CY"
  of 7: "VT_DATE"
  of 8: "VT_BSTR"
  of 9: "VT_DISPATCH"
  of 10: "VT_ERROR"
  of 11: "VT_BOOL"
  of 12: "VT_VARIANT"
  of 13: "VT_UNKNOWN"
  of 16: "VT_I1"
  of 17: "VT_UI1"
  of 18: "VT_UI2"
  of 19: "VT_UI4"
  of 20: "VT_I8"
  of 21: "VT_UI8"
  of 22: "VT_INT"
  of 23: "VT_UINT"
  else: "VT_" & $(vt and 0x0FFFu16)

proc flagText(vt: uint16): string =
  result = baseName(vt)
  if (vt and 0x2000u16) != 0: result.add "|VT_ARRAY"
  if (vt and 0x4000u16) != 0: result.add "|VT_BYREF"
  if (vt and 0x1000u16) != 0: result.add "|VT_VECTOR"

proc unitHex(p: ptr uint16, n: int): string =
  let shown = min(n, 32)
  result = ""
  for i in 0..<shown:
    if i > 0: result.add " "
    result.add toHex(int(cast[ptr UncheckedArray[uint16]](p)[i]), 4)
  if n > shown:
    result.add " ... total=" & $n

type Axis = object
  lo, hi, count: int32

proc axesOf(sa: ptr SAFEARRAY): seq[Axis] =
  let dims = int(SafeArrayGetDim(sa))
  if dims < 0 or dims > 8:
    raise newException(ValueError, "unexpected array rank")
  result = newSeq[Axis](dims)
  for i in 0..<dims:
    var lo, hi: LONG
    if SafeArrayGetLBound(sa, UINT(i + 1), addr lo) < 0 or
        SafeArrayGetUBound(sa, UINT(i + 1), addr hi) < 0:
      raise newException(ValueError, "SafeArray bounds failed")
    let count = int64(hi) - int64(lo) + 1
    if count < 0 or count > high(int32).int64:
      raise newException(ValueError, "array extent is out of range")
    result[i] = Axis(lo: lo.int32, hi: hi.int32, count: int32(count))

proc product(axes: openArray[Axis]): int64 =
  result = 1
  for axis in axes:
    if axis.count < 0: return -1
    if axis.count == 0: return 0
    if result > MaxEcho div int64(axis.count): return -1
    result *= int64(axis.count)

proc arrayPtr(v: var VARIANT): ptr SAFEARRAY =
  let vt = v.vt.uint16
  if (vt and VT_ARRAY.uint16) == 0: return nil
  if (vt and VT_BYREF.uint16) != 0:
    if v.pparray == nil: return nil
    return v.pparray[]
  v.parray

proc describeError(code: int32): string =
  let u = cast[uint32](code)
  result = "scode=" & "0x" & toHex(int(u), 8)
  if (u and 0xFFFF0000'u32) == 0x800A0000'u32:
    result.add "; excelErr=" & $(u and 0xFFFFu32)

proc describeScalar(v: var VARIANT): string =
  let base = v.vt.uint16 and 0x0FFFu16
  case base
  of 0: "value=empty"
  of 1: "value=null"
  of 2: "value=" & $v.iVal
  of 3: "value=" & $v.lVal
  of 4: "value=" & showFloat(v.fltVal.float64)
  of 5: "value=" & showFloat(v.dblVal)
  of 6:
    let raw = v.llVal
    # The sign is written apart: -0.5 has a whole part of 0. Unsigned, so that
    # the smallest int64 has a magnitude.
    let size = if raw < 0: 0'u64 - cast[uint64](raw) else: uint64(raw)
    "currencyRaw=" & $raw & "; scaled=" & (if raw < 0: "-" else: "") &
      $(size div 10000) & "." & align($(size mod 10000), 4, '0')
  of 7: "oleDate=" & showFloat(v.dblVal)
  of 8:
    if cast[pointer](v.bstrVal) == nil:
      "bstr=null"
    else:
      "sysLen=" & $SysStringLen(v.bstrVal)
  of 10: describeError(v.scode)
  of 11: "bool=" & $v.boolVal
  of 16: "value=" & $int(cast[int8](v.cVal))
  of 17: "value=" & $v.bVal
  of 20: "value=" & $v.llVal
  of 9: "dispatch=" & toHex(cast[uint](v.pdispVal))
  of 13: "unknown=" & toHex(cast[uint](v.punkVal))
  else: "value=unparsed"

proc describeArray(sa: ptr SAFEARRAY): string =
  if sa == nil: return "array=nil"
  var elem: VARTYPE
  if SafeArrayGetVartype(sa, addr elem) < 0:
    return "array=vartype-failed"
  let axes = axesOf(sa)
  result = "dims=" & $axes.len & "; elem=" & flagText(elem.uint16) &
    "; elemSize=" & $SafeArrayGetElemsize(sa)
  for i, axis in axes:
    result.add "; dim" & $(i + 1) & "=" & $axis.lo & ".." & $axis.hi
  let count = product(axes)
  if count == 0:
    result.add "; first=none"
  elif elem == VT_R8 and count > 0:
    var data: pointer = nil
    if SafeArrayAccessData(sa, addr data) < 0 or data == nil:
      result.add "; first=unreadable"
    else:
      try:
        result.add "; first=" & showFloat(cast[ptr float64](data)[])
      finally:
        discard SafeArrayUnaccessData(sa)
  elif elem == VT_VARIANT and count > 0:
    var data: pointer = nil
    if SafeArrayAccessData(sa, addr data) < 0 or data == nil:
      result.add "; first=unreadable"
    else:
      try:
        let cell = cast[ptr VARIANT](data)
        result.add "; firstVt=" & hex4(cell[].vt.uint16)
      finally:
        discard SafeArrayUnaccessData(sa)

proc describe(v: ptr VARIANT, depth: int): string =
  let vt = v[].vt.uint16
  result = "vt=" & hex4(vt) & "; flags=" & flagText(vt)
  let byref = (vt and VT_BYREF.uint16) != 0
  let isArray = (vt and VT_ARRAY.uint16) != 0
  result.add "; byref=" & (if byref: "yes" else: "no")
  result.add "; array=" & (if isArray: "yes" else: "no")
  if byref and not isArray and (vt and 0x0FFFu16) == VT_VARIANT.uint16:
    if depth == 0 and v[].pvarVal != nil:
      result.add "; target=[" & describe(v[].pvarVal, depth + 1) & "]"
    elif v[].pvarVal == nil:
      result.add "; target=null"
    return
  if isArray:
    result.add "; " & describeArray(arrayPtr(v[]))
    return
  if byref:
    case vt and 0x0FFFu16
    of 5:
      if v[].pdblVal == nil: result.add "; value=null"
      else: result.add "; value=" & showFloat(v[].pdblVal[])
    of 3:
      if v[].plVal == nil: result.add "; value=null"
      else: result.add "; value=" & $v[].plVal[]
    else: result.add "; value=byref-unparsed"
    return
  result.add "; " & describeScalar(v[])

proc requireResult(result: ptr VARIANT) =
  # guard: nil-result. A nil result pointer is refused instead of written.
  if result == nil:
    raise newException(ValueError, "nil-result")

proc readText(text: ptr uint16): string =
  # guard: nil-text. A null StrPtr is reported, not dereferenced.
  if text == nil:
    return "null=yes; prefixBytes=none; prefixChars=none; units=none"
  let prefix = cast[ptr int32](cast[uint](text) - 4)[]
  if prefix < 0:
    return "null=no; prefixBytes=" & $prefix & "; prefixChars=unreadable; units=unread"
  if prefix mod 2 != 0:
    return "null=no; prefixBytes=" & $prefix & "; prefixChars=unaligned; units=unread"
  let chars = int(prefix div 2)
  result = "null=no; prefixBytes=" & $prefix & "; prefixChars=" & $chars &
    "; sysLen=" & $SysStringLen(cast[BSTR](text)) & "; units=" & unitHex(text, chars)

proc createRank2(kind: VARTYPE, rows, cols: int32): ptr SAFEARRAY =
  if rows < 0 or cols < 0:
    raise newException(ValueError, "negative extent")
  var bounds: array[2, SAFEARRAYBOUND]
  # bounds[0] is dimension 1 (rows). Confirmed with oleaut32 under Wine.
  bounds[0] = SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: 1)
  bounds[1] = SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1)
  result = SafeArrayCreate(kind, 2, addr bounds[0])
  if result == nil:
    raise newException(ValueError, "SafeArrayCreate failed")

proc setDouble(sa: ptr SAFEARRAY, row, col: LONG, value: float64) =
  var idx = [row, col]
  var data: pointer = nil
  if SafeArrayPtrOfIndex(sa, addr idx[0], addr data) < 0 or data == nil:
    raise newException(ValueError, "SafeArrayPtrOfIndex failed")
  cast[ptr float64](data)[] = value

proc setCell(sa: ptr SAFEARRAY, row, col: LONG): ptr VARIANT =
  var idx = [row, col]
  var data: pointer = nil
  if SafeArrayPtrOfIndex(sa, addr idx[0], addr data) < 0 or data == nil:
    raise newException(ValueError, "SafeArrayPtrOfIndex failed")
  result = cast[ptr VARIANT](data)
  VariantInit(result)

proc finishArray(dest: ptr VARIANT, kind: VARTYPE, sa: ptr SAFEARRAY) =
  discard VariantClear(dest)
  dest[].vt = VARTYPE(kind.uint16 or VT_ARRAY.uint16)
  dest[].parray = sa

proc copyDoubles(src: ptr SAFEARRAY, axes: seq[Axis], dest: ptr VARIANT) =
  let count = product(axes)
  if count < 0:
    raise newException(ValueError, "array is larger than 300000 x 128")
  var bounds = newSeq[SAFEARRAYBOUND](axes.len)
  for i, axis in axes:
    bounds[i] = SAFEARRAYBOUND(cElements: ULONG(axis.count), lLbound: axis.lo)
  let made = SafeArrayCreate(VT_R8, UINT(axes.len), addr bounds[0])
  if made == nil:
    raise newException(ValueError, "SafeArrayCreate failed")
  if count > 0:
    var fromData: pointer = nil
    var toData: pointer = nil
    if SafeArrayAccessData(src, addr fromData) < 0 or fromData == nil:
      discard SafeArrayDestroy(made)
      raise newException(ValueError, "source array is not readable")
    try:
      if SafeArrayAccessData(made, addr toData) < 0 or toData == nil:
        raise newException(ValueError, "result array is not writable")
      try:
        copyMem(toData, fromData, count * sizeof(float64))
      finally:
        discard SafeArrayUnaccessData(made)
    finally:
      discard SafeArrayUnaccessData(src)
  finishArray(dest, VT_R8, made)

proc echoResolved(v: ptr VARIANT, dest: ptr VARIANT) =
  # guard: echo-shape. A scalar or an unsupported array is a status 1 message.
  if v == nil:
    raise newException(ValueError, "nil input")
  var current = v
  let vt0 = current[].vt.uint16
  if (vt0 and VT_BYREF.uint16) != 0 and (vt0 and VT_ARRAY.uint16) == 0 and
      (vt0 and 0x0FFFu16) == VT_VARIANT.uint16 and current[].pvarVal != nil:
    current = current[].pvarVal
  let vt = current[].vt.uint16
  if (vt and VT_ARRAY.uint16) == 0:
    raise newException(ValueError, "expected a 1-D or 2-D number array; saw " &
      describe(v, 0))
  let sa = arrayPtr(current[])
  if sa == nil:
    raise newException(ValueError, "array pointer is null; saw " & describe(v, 0))
  let axes = axesOf(sa)
  if axes.len notin 1..2:
    raise newException(ValueError, "expected rank 1 or 2; saw " & describe(v, 0))
  var elem: VARTYPE
  if SafeArrayGetVartype(sa, addr elem) < 0:
    raise newException(ValueError, "SafeArrayGetVartype failed")
  if elem == VT_R8 and SafeArrayGetElemsize(sa) == UINT(sizeof(float64)):
    copyDoubles(sa, axes, dest)
    return
  if elem != VT_VARIANT or SafeArrayGetElemsize(sa) != UINT(sizeof(VARIANT)):
    raise newException(ValueError, "expected VT_R8 or VT_VARIANT elements; saw " &
      describe(v, 0))
  let count = product(axes)
  if count < 0:
    raise newException(ValueError, "array is larger than 300000 x 128")
  var bounds = newSeq[SAFEARRAYBOUND](axes.len)
  for i, axis in axes:
    bounds[i] = SAFEARRAYBOUND(cElements: ULONG(axis.count), lLbound: axis.lo)
  let made = SafeArrayCreate(VT_R8, UINT(axes.len), addr bounds[0])
  if made == nil:
    raise newException(ValueError, "SafeArrayCreate failed")
  if count == 0:
    finishArray(dest, VT_R8, made)
    return
  var fromData: pointer = nil
  var toData: pointer = nil
  if SafeArrayAccessData(sa, addr fromData) < 0 or fromData == nil:
    discard SafeArrayDestroy(made)
    raise newException(ValueError, "source array is not readable")
  try:
    if SafeArrayAccessData(made, addr toData) < 0 or toData == nil:
      raise newException(ValueError, "result array is not writable")
    try:
      let srcCells = cast[ptr UncheckedArray[VARIANT]](fromData)
      let dst = cast[ptr UncheckedArray[float64]](toData)
      for i in 0..<count:
        if srcCells[i].vt != VT_R8:
          raise newException(ValueError, "variant element " & $i & " is " &
            hex4(srcCells[i].vt.uint16) & ", expected VT_R8")
        dst[i] = srcCells[i].dblVal
    finally:
      discard SafeArrayUnaccessData(made)
  except CatchableError:
    discard SafeArrayUnaccessData(sa)
    discard SafeArrayDestroy(made)
    raise
  discard SafeArrayUnaccessData(sa)
  finishArray(dest, VT_R8, made)

proc probePing(slot: ptr VARIANT): int32 {.exportc: "probePing", dynlib, stdcall,
    raises: [].} =
  ## Writes the text ``pong`` (``pong-next`` in that build) into the result Variant.
  exportBody("probePing", slot):
    requireResult(slot)
    writeAscii(slot, PingText)
    StatusOk

proc probeText(text: ptr uint16, slot: ptr VARIANT): int32 {.
    exportc: "probeText", dynlib, stdcall, raises: [].} =
  ## Reports the UTF-16 length prefix and code units at ``text`` (a ``StrPtr``).
  exportBody("probeText", slot):
    requireResult(slot)
    writeAscii(slot, readText(text))
    StatusOk

proc probeTextOut(slot: ptr VARIANT): int32 {.exportc: "probeTextOut", dynlib, stdcall,
    raises: [].} =
  ## Writes J, o-umlaut, r, g, an embedded NUL, a rocket surrogate pair, and X.
  exportBody("probeTextOut", slot):
    requireResult(slot)
    writeUnits(slot, TextOutUnits)
    StatusOk

proc probeVariant(value: ptr VARIANT, slot: ptr VARIANT): int32 {.
    exportc: "probeVariant", dynlib, stdcall, raises: [].} =
  ## Reports VARTYPE bits, byref, and array bounds of ``value``.
  exportBody("probeVariant", slot):
    requireResult(slot)
    # guard: nil-variant. A null ByRef Variant pointer is reported, not read.
    if value == nil:
      writeAscii(slot, "ptr=null")
    else:
      writeAscii(slot, describe(value, 0))
    StatusOk

proc probeScale(x: float64, slot: ptr VARIANT): int32 {.exportc: "probeScale", dynlib,
    stdcall, raises: [].} =
  ## Writes ``x * 2`` as ``VT_R8`` into the result Variant.
  exportBody("probeScale", slot):
    requireResult(slot)
    discard VariantClear(slot)
    slot[].vt = VT_R8
    slot[].dblVal = x * 2.0
    StatusOk

proc probeDoubleGrid(rows, cols: int32, slot: ptr VARIANT): int32 {.
    exportc: "probeDoubleGrid", dynlib, stdcall, raises: [].} =
  ## Writes a 1-based ``VT_R8`` rectangle. Cell ``(r, c)`` is ``r * 1000 + c``.
  exportBody("probeDoubleGrid", slot):
    requireResult(slot)
    if rows notin 1..MaxGrid or cols notin 1..MaxGrid:
      raise newException(ValueError, "rows and cols must be 1.." & $MaxGrid)
    let sa = createRank2(VT_R8, rows, cols)
    for r in 1..rows:
      for c in 1..cols:
        setDouble(sa, r, c, float64(r) * 1000.0 + float64(c))
    finishArray(slot, VT_R8, sa)
    StatusOk

proc probeVariantGrid(rows, cols: int32, slot: ptr VARIANT): int32 {.
    exportc: "probeVariantGrid", dynlib, stdcall, raises: [].} =
  ## Writes a 1-based variant rectangle: 1.5, text abc, Empty, and True, then numbers.
  exportBody("probeVariantGrid", slot):
    requireResult(slot)
    if rows notin 1..MaxGrid or cols notin 1..MaxGrid:
      raise newException(ValueError, "rows and cols must be 1.." & $MaxGrid)
    let sa = createRank2(VT_VARIANT, rows, cols)
    for r in 1..rows:
      for c in 1..cols:
        let cell = setCell(sa, r, c)
        if r == 1 and c == 1:
          cell[].vt = VT_R8
          cell[].dblVal = 1.5
        elif r == 1 and c == 2:
          const abc = [0x0061'u16, 0x0062, 0x0063]
          cell[].vt = VT_BSTR
          cell[].bstrVal = SysAllocStringLen(cast[ptr OLECHAR](addr abc[0]), 3)
        elif r == 2 and c == 1:
          cell[].vt = VT_EMPTY
        elif r == 2 and c == 2:
          cell[].vt = VT_BOOL
          cell[].boolVal = VARIANT_TRUE
        else:
          cell[].vt = VT_R8
          cell[].dblVal = float64(r) * 1000.0 + float64(c)
    finishArray(slot, VT_VARIANT, sa)
    StatusOk

proc probeInt64(slot: ptr VARIANT): int32 {.exportc: "probeInt64", dynlib, stdcall,
    raises: [].} =
  ## Writes ``VT_I8`` 9223372036854775807 into the result Variant.
  exportBody("probeInt64", slot):
    requireResult(slot)
    discard VariantClear(slot)
    slot[].vt = VT_I8
    slot[].llVal = Int64Probe
    StatusOk

proc probeSpecial(kind: int32, slot: ptr VARIANT): int32 {.exportc: "probeSpecial",
    dynlib, stdcall, raises: [].} =
  ## ``kind`` 1 NaN, 2 +Inf, 3 -Inf, 4 a 0-by-2 ``VT_R8`` array.
  exportBody("probeSpecial", slot):
    requireResult(slot)
    # guard: special-kind. An unknown kind is status 1, not an empty success.
    if kind notin 1..4:
      raise newException(ValueError, "kind must be 1..4")
    if kind == 4:
      finishArray(slot, VT_R8, createRank2(VT_R8, 0, 2))
    else:
      discard VariantClear(slot)
      slot[].vt = VT_R8
      if kind == 1: slot[].dblVal = NaN
      elif kind == 2: slot[].dblVal = Inf
      else: slot[].dblVal = -Inf
    StatusOk

proc probeEchoDoubles(input: ptr VARIANT, slot: ptr VARIANT): int32 {.
    exportc: "probeEchoDoubles", dynlib, stdcall, raises: [].} =
  ## Copies a 1-D or 2-D number table into a fresh ``VT_R8`` array.
  exportBody("probeEchoDoubles", slot):
    requireResult(slot)
    echoResolved(input, slot)
    StatusOk

proc probeFail(slot: ptr VARIANT): int32 {.exportc: "probeFail", dynlib, stdcall,
    raises: [].} =
  ## Returns 2 and the message a caller turns into ``Err.Raise 20003``.
  exportBody("probeFail", slot):
    requireResult(slot)
    writeAscii(slot, "probeFail: deliberate status 2")
    StatusFail
