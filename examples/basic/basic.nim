## basic.nim — nimvba basic example DLL.
##
## Demonstrates idiomatic Nim types — plain int32/float64, seq[T] for arrays,
## seq[seq[T]] for Excel ranges, and comprehensive VbaVariant dispatch for
## handling all COM Variant types that VBA can send.
##
## Build (Windows, from project root):
##
##   nim c --app:lib --noMain --gc:orc -d:release ^
##         -o:examples/basic/NimBasic.dll examples/basic/basic.nim
##
## Then import ``Basic.bas`` into the Excel VBA IDE (Alt-F11 -> File -> Import).
## Copy ``NimBasic.dll`` to the same folder as your workbook.

import nimvba
import std/math
import std/strformat

setVbaDllName("NimBasic.dll")
nimvbaSetup()

# ── Arithmetic ─────────────────────────────────────────────────────────────

proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  a + b

proc nimSubtract*(a, b: int32): int32 {.vbaExport.} =
  a - b

proc nimMultiply*(a, b: int32): int32 {.vbaExport.} =
  a * b

proc nimDivide*(a, b: float64): float64 {.vbaExport.} =
  ## Returns 0.0 when b is zero (safe: no exception crosses DLL boundary).
  if b == 0.0:
    0.0
  else:
    a / b

# ── func keyword also works with {.vbaExport.} ─────────────────────────────

func nimSquare*(x: float64): float64 {.vbaExport.} =
  x * x

func nimClamp*(x, lo, hi: float64): float64 {.vbaExport.} =
  ## Clamp x to the range [lo, hi].  func and proc are both supported.
  if x < lo:
    lo
  elif x > hi:
    hi
  else:
    x

# ── 1-D array — just use seq[T] ────────────────────────────────────────────

proc nimSumArray*(data: seq[float64]): float64 {.vbaExport.} =
  for x in data:
    result += x

proc nimMean*(data: seq[float64]): float64 {.vbaExport.} =
  if data.len == 0:
    return 0.0
  for x in data:
    result += x
  result / float64(data.len)

proc nimScaleArray*(data: seq[float64], factor: float64): seq[float64] {.vbaExport.} =
  ## Return a new array with every element multiplied by factor.
  ## VBA receives the result as a Variant containing a 1-D SAFEARRAY.
  result = newSeq[float64](data.len)
  for i, x in data:
    result[i] = x * factor

# ── Excel range round-trip — seq[seq[T]] ───────────────────────────────────

proc nimDoubleRange*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Multiply every cell in a 2-D range by 2 and return the modified grid.
  result = grid
  for row in result.mitems:
    for cell in row.mitems:
      cell *= 2.0

# ── VbaVariant — comprehensive type dispatch ────────────────────────────────
#
# VBA can send any Variant type: Long, Double, String, Boolean, or an array.
# Use varKind() to switch on the runtime type, then the typed accessor.
#
# IMPORTANT: the function signature uses VbaVariant (= COM VARIANT) for full
# flexibility.  For purely numeric work, prefer seq[T] — it is cleaner.

proc nimDescribeVariant*(v: VbaVariant): VbaVariant {.vbaExport.} =
  ## Return a String Variant describing what type and value was received.
  ## Demonstrates the full varKind dispatch pattern.
  try:
    let desc =
      case v.varKind
      of vvEmpty:
        "Empty"
      of vvNull:
        "Null"
      of vvBool:
        (if v.asBool: "Boolean: True" else: "Boolean: False")
      of vvByte:
        fmt"Byte: {v.asInt32}"
      of vvInteger:
        fmt"Integer: {v.asInt32}"
      of vvLong:
        fmt"Long: {v.asInt32}"
      of vvSingle:
        fmt"Single: {v.asFloat64}"
      of vvDouble:
        fmt"Double: {v.asFloat64}"
      of vvCurrency:
        fmt"Currency: {v.asFloat64}"
      of vvDate:
        fmt"Date (OLE serial): {v.asFloat64}"
      of vvString:
        fmt"String: {v.asString}"
      of vvError:
        fmt"Error: {v.varTypeName}"
      of vvArray:
        let s = asSeq[float64](v)
        fmt"Array({s.len} Double elements)"
      of vvUnknown:
        fmt"Unknown type: {v.varTypeName}"
    toVbaVariant(desc)
  except CatchableError:
    toVbaVariant("Error")

proc nimDoubleAny*(v: VbaVariant): VbaVariant {.vbaExport.} =
  ## Double the numeric content of a Variant regardless of its type.
  ## Returns the same type as was passed in.
  ## Demonstrates type-preserving round-trips.
  try:
    case v.varKind
    of vvByte, vvInteger, vvLong:
      toVbaVariant(v.asInt32 * 2'i32)
    of vvSingle, vvDouble, vvCurrency, vvDate:
      toVbaVariant(v.asFloat64 * 2.0)
    of vvBool:
      toVbaVariant(v.asBool) # booleans: unchanged
    of vvString:
      toVbaVariant(v.asString & v.asString) # strings: repeat
    of vvArray:
      # 1-D numeric array: double every element and return as Variant
      let data = asSeq[float64](v)
      var res = newSeq[float64](data.len)
      for i, x in data:
        res[i] = x * 2.0
      toVbaVariant(res)
    of vvEmpty, vvNull:
      v # pass-through
    of vvError:
      v # pass-through error codes unchanged
    of vvUnknown:
      v # pass-through unknown types safely
  except CatchableError:
    v

proc nimArrayFromNim*(n: int32): VbaVariant {.vbaExport.} =
  ## Demonstrates building a Variant array entirely in Nim and returning it.
  ## VBA receives a 1-D Variant array that can be written to a Range or
  ## iterated with For Each.
  ##
  ## Example in VBA::
  ##
  ##   Dim v As Variant
  ##   v = nimArrayFromNim(5)
  ##   Range("A1").Resize(1, 5).Value = v
  var data = newSeq[float64](n)
  for i in 0 ..< n:
    data[i] = float64(i + 1) * 1.1
  toVbaVariant(data)

proc nimGrid3x3*(): VbaVariant {.vbaExport.} =
  ## Return a hardcoded 3×3 2-D Variant array — shows round-trip with no input.
  ##
  ## VBA usage::
  ##
  ##   Dim v As Variant
  ##   v = nimGrid3x3()
  ##   Range("A1:C3").Value = v
  let grid = @[@[1.0, 2.0, 3.0], @[4.0, 5.0, 6.0], @[7.0, 8.0, 9.0]]
  toVbaVariant(grid)

# ── UDT / struct round-trip ────────────────────────────────────────────────

type Rectangle {.bycopy.} = object
  width*: int32
  height*: int32

proc nimRectArea*(r: ptr Rectangle): int32 {.vbaExport.} =
  r[].width * r[].height

proc nimRectPerimeter*(r: ptr Rectangle): int32 {.vbaExport.} =
  2 * (r[].width + r[].height)

# ── VbaString — correct UTF-16 / BSTR string exchange with VBA ────────────
#
# VBA passes ``String`` parameters as BSTR* (pointer to a UTF-16 string).
# Declare parameters as ``VbaString`` instead of ``string`` or ``cstring``
# to get the correct ABI.  nimvba unpacks the BSTR* to a Nim ``string``
# automatically; inside the proc body use plain string operations.

proc nimStringLen*(s: VbaString): int32 {.vbaExport.} =
  ## Return the UTF-8 length (in bytes) of the string VBA sent.
  int32(string(s).len)

proc nimStringPrefix*(s: VbaString, n: int32): VbaString {.vbaExport.} =
  ## Return the first ``n`` characters of the string (safe: clamps to length).
  let src = string(s)
  let take = min(n.int, src.len)
  VbaString(src[0 ..< take])

# ── Emit the VBA module ────────────────────────────────────────────────────
generateVbaModule("examples/basic/Basic.bas", dllName = "NimBasic.dll")
