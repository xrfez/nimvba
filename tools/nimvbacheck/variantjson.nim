## JSON values to a stub's arguments, and a result VARIANT back to JSON.
##
## In: numbers by the parameter's VBA type, `true`/`false` for a Boolean (passed as an
## `int32`, -1 or 0), text as a BSTR (UTF-16 with its length prefix), `null` for a String as
## the null pointer (VBA's `vbNullString`). A Variant parameter takes `null` (Empty), a
## number (Double), text, `true`/`false`, `{"error": 2015}` (a worksheet error value,
## SCODE 0x800A07DF), a JSON array as a 1-D Variant array starting at 0 (like VBA's
## `Array`), or an array of equally long arrays as a 2-D one starting at (1, 1) (like
## `Range.Value2`), rows first.
##
## A parameter's `default` is VBA literal text, not JSON: `vbaLiteral` reads it.
##
## Out: Empty as `null`, numbers, text as UTF-8, Booleans, an error value as
## `{"error": 2015}`, 1-D arrays as JSON arrays and 2-D arrays as arrays of rows, nested
## Variants recursively. A Variant type with no JSON form is shown as `{"vartype": N}`.

import std/[json, math, parseutils, strutils, unicode]
import winim/inc/[objbase, windef, winerror]
import ./manifest

type ArgumentError* = object of ValueError
  ## A JSON value the parameter cannot take; raised before the call.

const
  excelErrorBase = 0x800A0000'u32 ## CVErr(n) is this SCODE plus n
  maxSingle = 3.4028234663852886e38

func uEscape(text: string; i: int): int =
  ## The code unit of a `\uXXXX` at `i`, or -1 when `text[i]` is not one.
  if i + 5 >= text.len or text[i] != '\\' or text[i + 1] notin {'u', 'U'}:
    return -1
  var n = 0
  for k in i + 2 .. i + 5:
    let c = text[k]
    if c in {'0' .. '9'}: n = n * 16 + ord(c) - ord('0')
    elif c in {'a' .. 'f'}: n = n * 16 + ord(c) - ord('a') + 10
    elif c in {'A' .. 'F'}: n = n * 16 + ord(c) - ord('A') + 10
    else: return -1
  n

func loneSurrogate*(text: string): string =
  ## The `\uXXXX` that is not half of a surrogate pair, or "" when every escape is valid
  ## UTF-16. A high surrogate must be followed immediately by a low one.
  var i = 0
  while i < text.len:
    let cp = uEscape(text, i)
    if cp < 0:
      inc i
    elif cp in 0xD800 .. 0xDBFF and uEscape(text, i + 6) in 0xDC00 .. 0xDFFF:
      i += 12
    elif cp in 0xD800 .. 0xDFFF:
      return text[i .. i + 5]
    else:
      i += 6

proc refuse(where, expected: string; got: JsonNode) {.noreturn.} =
  raise newException(ArgumentError, where & ": expected " & expected & ", got " & $got)

proc utf16(s, where: string): seq[uint16] =
  ## The UTF-16 of `s`; raises `ArgumentError` when `s` is not valid UTF-8.
  if validateUtf8(s) >= 0:
    refuse(where, "valid UTF-8 text", %s)
  for r in s.runes:
    let cp = int(r)
    if cp >= 0x10000:
      result.add uint16(0xD800 + ((cp - 0x10000) shr 10))
      result.add uint16(0xDC00 + ((cp - 0x10000) and 0x3FF))
    else:
      result.add uint16(cp)

proc toBstr(s, where: string): BSTR =
  let units = utf16(s, where)
  result = SysAllocStringLen(if units.len > 0: cast[ptr OLECHAR](addr units[0]) else: nil,
    UINT(units.len))
  if pointer(result) == nil:
    raise newException(OSError, "SysAllocStringLen failed")

proc fromBstr(b: BSTR): string =
  ## The UTF-8 of a BSTR, embedded NULs kept; an unpaired surrogate becomes U+FFFD.
  let units = cast[ptr UncheckedArray[uint16]](b)
  let n = if pointer(b) == nil: 0 else: int(SysStringLen(b))
  var i = 0
  while i < n:
    let u = int(units[i])
    var cp = u
    if u in 0xD800..0xDBFF and i + 1 < n and int(units[i + 1]) in 0xDC00..0xDFFF:
      cp = 0x10000 + ((u - 0xD800) shl 10) + (int(units[i + 1]) - 0xDC00)
      inc i
    elif u in 0xD800..0xDFFF:
      cp = 0xFFFD
    result.add toUTF8(Rune(cp))
    inc i

proc wholeNumber(j: JsonNode; lo, hi: int64; where, vba: string): int64 =
  if j.kind != JInt or j.getBiggestInt < lo or j.getBiggestInt > hi:
    refuse(where, "a whole number from " & $lo & " to " & $hi & " (" & vba & ")", j)
  j.getBiggestInt

proc number(j: JsonNode; limit: float64; where, vba: string): float64 =
  result =
    case j.kind
    of JInt: float64(j.getBiggestInt)
    of JFloat: j.getFloat
    else: refuse(where, "a number (" & vba & ")", j)
  if abs(result) > limit:
    refuse(where, "a number a " & vba & " holds", j)

proc errorScode(j: JsonNode; where: string): SCODE =
  ## `{"error": n}`: n from 0 to 65535 is the worksheet error CVErr(n); another int32 is
  ## the SCODE itself.
  let n = j.getOrDefault("error")
  if j.len != 1 or n == nil or n.kind != JInt or n.getBiggestInt notin
      int64(low(int32))..int64(high(int32)):
    refuse(where, "{\"error\": <code>} for an error value", j)
  let code = n.getBiggestInt
  if code in 0..0xFFFF: cast[SCODE](excelErrorBase or uint32(code)) else: SCODE(code)

proc scalarVariant(j: JsonNode; v: var VARIANT; where: string) =
  case j.kind
  of JNull:
    v.vt = VT_EMPTY
  of JBool:
    v.vt = VT_BOOL
    v.boolVal = if j.getBool: VARIANT_TRUE else: VARIANT_FALSE
  of JInt, JFloat:
    v.vt = VT_R8
    v.dblVal = number(j, Inf, where, "Double")
  of JString:
    v.bstrVal = toBstr(j.getStr, where)
    v.vt = VT_BSTR
  of JObject:
    v.vt = VT_ERROR
    v.scode = errorScode(j, where)
  of JArray:
    refuse(where, "one value", j)

proc newArray(dims: openArray[(int, int)]): ptr SAFEARRAY =
  ## A Variant SAFEARRAY with the given (lower bound, count) per dimension, left first.
  var bounds: seq[SAFEARRAYBOUND]
  for (lower, count) in dims:
    bounds.add SAFEARRAYBOUND(cElements: ULONG(count), lLbound: LONG(lower))
  result = SafeArrayCreate(VT_VARIANT, UINT(bounds.len), addr bounds[0])
  if result == nil:
    raise newException(OSError, "SafeArrayCreate failed")

proc put(a: ptr SAFEARRAY; indices: openArray[LONG]; j: JsonNode; where: string) =
  var v: VARIANT
  scalarVariant(j, v, where)
  let hr = SafeArrayPutElement(a, addr indices[0], addr v)
  discard VariantClear(addr v)
  if hr != S_OK:
    raise newException(OSError, "SafeArrayPutElement failed: " & $hr)

proc arrayVariant(j: JsonNode; v: var VARIANT; where: string) =
  ## A JSON array as a 1-D Variant array from 0, or an array of rows as a 2-D one from
  ## (1, 1); the shape is checked before anything is allocated.
  var rows = false
  for e in j:
    rows = rows or e.kind == JArray
  if rows:
    let width = if j.len > 0: j[0].len else: 0
    for r, row in j.elems:
      if row.kind != JArray:
        refuse(where & " row " & $(r + 1), "an array like row 1 (a table)", row)
      if row.len != width:
        refuse(where & " row " & $(r + 1), $width & " values like row 1", row)
      for c, e in row.elems:
        if e.kind == JArray:
          refuse(where & " row " & $(r + 1) & " column " & $(c + 1),
            "one value (a table has two levels)", e)
  let a = if rows: newArray([(1, j.len), (1, j[0].len)]) else: newArray([(0, j.len)])
  try:
    for r, row in j.elems:
      if rows:
        for c, e in row.elems:
          put(a, [LONG(r + 1), LONG(c + 1)], e, where)
      else:
        put(a, [LONG(r)], row, where)
  except ArgumentError, OSError:
    discard SafeArrayDestroy(a)
    raise
  v.vt = VT_ARRAY or VT_VARIANT
  v.parray = a

proc toVariant*(j: JsonNode; v: var VARIANT; where: string) =
  ## The Variant a stub's `VARIANT *` parameter receives for `j`; `v` must be Empty. Raises
  ## `ArgumentError`, naming `where`, for a value it cannot take.
  if j.kind == JArray: arrayVariant(j, v, where) else: scalarVariant(j, v, where)

func vbaNumber(text: string): bool =
  ## `text` is a VBA number: optional sign, digits, optional fraction, optional exponent.
  var i = 0
  if text.len > 0 and text[0] in {'+', '-'}:
    i = 1
  var digit = false
  var dot = false
  var exp = false
  while i < text.len:
    let c = text[i]
    if c in {'0'..'9'}:
      digit = true
    elif c == '.' and not dot and not exp:
      dot = true
    elif c in {'e', 'E'} and not exp and digit:
      exp = true
      digit = false
      if i + 1 < text.len and text[i + 1] in {'+', '-'}:
        inc i
    else:
      return false
    inc i
  digit

func vbaLiteral*(text, where: string): JsonNode =
  ## The JSON value of a VBA literal: a number, `True`/`False`, or a `"..."` string
  ## (`""` inside the quotes is one quote). Raises `ArgumentError` when `text` is not one.
  if cmpIgnoreCase(text, "True") == 0:
    return %true
  if cmpIgnoreCase(text, "False") == 0:
    return %false
  if text.len >= 2 and text[0] == '"':
    if text[^1] != '"':
      raise newException(ArgumentError, where & ": default " & text &
        " is not a VBA literal (a number, True, False, or a \"quoted\" string)")
    var s = ""
    var i = 1
    while i < text.len - 1:
      if text[i] == '"':
        if i + 1 < text.len - 1 and text[i + 1] == '"':
          s.add '"'
          i += 2
        else:
          raise newException(ArgumentError, where & ": default " & text &
            " has a quote that is not doubled")
      else:
        s.add text[i]
        inc i
    return %s
  if vbaNumber(text):
    if '.' notin text and 'e' notin text and 'E' notin text:
      var whole: BiggestInt
      if parseBiggestInt(text, whole) == text.len:
        return %whole
    var frac: float
    if parseFloat(text, frac) == text.len:
      return %frac
  raise newException(ArgumentError, where & ": default \"" & text &
    "\" is not a VBA literal (a number, True, False, or a \"quoted\" string)")

proc toArg*(j: JsonNode; kind: ArgKind; v: var VARIANT; where: string): VARTYPE =
  ## Fills `v` with the by-value argument of a scalar parameter and returns the type
  ## `DispCallFunc` passes it as. Integers are stored sign-extended to 64 bits, the width
  ## `DispCallFunc` copies. Raises `ArgumentError`, naming `where`, for a value it cannot take.
  assert kind != akVariant
  let vba = $kind
  case kind
  of akInt16:
    v.llVal = wholeNumber(j, low(int16), high(int16), where, vba)
    result = VT_I2
  of akInt32:
    v.llVal = wholeNumber(j, low(int32), high(int32), where, vba)
    result = VT_I4
  of akInt64:
    v.llVal = wholeNumber(j, low(int64), high(int64), where, vba)
    result = VT_I8
  of akUInt8:
    v.llVal = wholeNumber(j, 0, 255, where, vba)
    result = VT_UI1
  of akFloat32:
    v.fltVal = float32(number(j, maxSingle, where, vba))
    result = VT_R4
  of akFloat64:
    v.dblVal = number(j, Inf, where, vba)
    result = VT_R8
  of akBool:
    if j.kind != JBool:
      refuse(where, "true or false (Boolean)", j)
    v.llVal = if j.getBool: -1 else: 0
    result = VT_I4
  of akText:
    if j.kind notin {JString, JNull}:
      refuse(where, "text (String) or null", j)
    if j.kind == JString:
      v.bstrVal = toBstr(j.getStr, where)
    result = VT_BSTR
  of akVariant:
    discard
  v.vt = result

proc floatJson(x: float64): JsonNode =
  case classify(x)
  of fcNan: %"NaN"
  of fcInf: %"Infinity"
  of fcNegInf: %"-Infinity"
  else: %x

proc toJson*(v: ptr VARIANT): JsonNode

proc scalarJson(vt: VARTYPE; p: pointer): JsonNode =
  ## The JSON of a value of type `vt` stored at `p`.
  case vt
  of VT_EMPTY: newJNull()
  of VT_I2: %cast[ptr int16](p)[]
  of VT_I4, VT_INT: %cast[ptr int32](p)[]
  of VT_I8: %cast[ptr int64](p)[]
  of VT_UI1: %cast[ptr uint8](p)[]
  of VT_R4: floatJson(float64(cast[ptr float32](p)[]))
  of VT_R8, VT_DATE: floatJson(cast[ptr float64](p)[])
  of VT_CY: %(float64(cast[ptr int64](p)[]) / 10000)
  of VT_BOOL: %(cast[ptr int16](p)[] != 0)
  of VT_BSTR: %fromBstr(cast[ptr BSTR](p)[])
  of VT_ERROR:
    let scode = cast[ptr uint32](p)[]
    if (scode and 0xFFFF0000'u32) == excelErrorBase: %*{"error": int(scode and 0xFFFF)}
    else: %*{"error": cast[int32](scode)}
  of VT_VARIANT: toJson(cast[ptr VARIANT](p))
  else: %*{"vartype": int(vt)}

proc arrayJson(a: ptr SAFEARRAY; vt: VARTYPE): JsonNode =
  ## 1-D as a JSON array, 2-D as an array of rows; more dimensions by their type only.
  let dims = if a == nil: 0 else: int(SafeArrayGetDim(a))
  if dims notin 1..2:
    return %*{"vartype": int(vt or VT_ARRAY), "dimensions": dims}
  var lower, upper: array[2, LONG]
  for d in 0 ..< dims:
    discard SafeArrayGetLBound(a, UINT(d + 1), addr lower[d])
    discard SafeArrayGetUBound(a, UINT(d + 1), addr upper[d])
  proc at(indices: openArray[LONG]): JsonNode =
    var p: pointer = nil
    discard SafeArrayPtrOfIndex(a, addr indices[0], addr p)
    scalarJson(vt, p)
  result = newJArray()
  for r in lower[0] .. upper[0]:
    if dims == 1:
      result.add at([r])
    else:
      var row = newJArray()
      for c in lower[1] .. upper[1]:
        row.add at([r, c])
      result.add row

proc toJson*(v: ptr VARIANT): JsonNode =
  ## The JSON of the Variant at `v`, which stays as it is.
  let vt = v[].vt
  let base = VARTYPE(vt.uint16 and not (VT_ARRAY.uint16 or VT_BYREF.uint16))
  if (vt and VT_ARRAY) != 0:
    let a = if (vt and VT_BYREF) != 0: cast[ptr ptr SAFEARRAY](v[].byref)[] else: v[].parray
    arrayJson(a, base)
  elif (vt and VT_BYREF) != 0:
    scalarJson(base, v[].byref)
  else:
    scalarJson(vt, addr v[].llVal)

proc text*(v: ptr VARIANT): string =
  ## The text a failing stub leaves in its result, or the result as JSON if it is not text.
  if v[].vt == VT_BSTR: fromBstr(v[].bstrVal) else: $toJson(v)
