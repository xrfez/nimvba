## basic.nim — nimvba basic example DLL.
##
## Demonstrates idiomatic Nim types — plain int32/float64, seq[T] for arrays,
## seq[seq[T]] for Excel ranges, VbaVariant for COM flexibility, and a UDT
## round-trip.  No manual ptr UncheckedArray, no separate count parameter.
##
## Build (Windows, from project root):
##
##   nim c --app:lib --noMain --gc:orc -d:release ^
##         -o:examples/basic/NimBasic.dll examples/basic/basic.nim
##
## Then import ``Basic.bas`` into the Excel VBA IDE (Alt-F11 -> File -> Import).
## Copy ``NimBasic.dll`` to the same folder as your workbook.

import nimvba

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
  ## Returns 0.0 when b is zero.
  if b == 0.0: 0.0 else: a / b

# ── Comparison ─────────────────────────────────────────────────────────────

proc nimMax*(a, b: int32): int32 {.vbaExport.} =
  if a >= b: a else: b

proc nimMin*(a, b: int32): int32 {.vbaExport.} =
  if a <= b: a else: b

proc nimIsPositive*(n: int32): int32 {.vbaExport.} =
  ## 1 = true, 0 = false.  VBA Boolean is Long (0 / non-zero).
  if n > 0: 1 else: 0

# ── 1-D array — just use seq[T] ────────────────────────────────────────────
# No ptr UncheckedArray, no separate count param.
# VBA passes the array ByRef As Variant; nimvba unpacks it automatically.

proc nimSumArray*(data: seq[float64]): float64 {.vbaExport.} =
  for x in data: result += x

proc nimMean*(data: seq[float64]): float64 {.vbaExport.} =
  if data.len == 0: return 0.0
  for x in data: result += x
  result / float64(data.len)

proc nimScaleArray*(data: seq[float64], factor: float64): seq[float64] {.vbaExport.} =
  ## Return a new 1-D array with every element multiplied by factor.
  ## VBA receives the result as a Variant containing a SAFEARRAY.
  result = newSeq[float64](data.len)
  for i, x in data: result[i] = x * factor

# ── Excel range round-trip — seq[seq[T]] ───────────────────────────────────
# Pass an entire worksheet range as a 2-D Variant array.

proc nimDoubleRange*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Multiply every cell in a 2-D range by 2 and return the modified grid.
  result = grid
  for row in result.mitems:
    for cell in row.mitems: cell *= 2.0

# ── Raw Variant — when you need full COM flexibility ───────────────────────

proc nimEcho*(v: VbaVariant): VbaVariant {.vbaExport.} =
  ## Round-trip a Variant unchanged — useful for debugging the pipeline.
  result = v

# ── UDT / struct round-trip ────────────────────────────────────────────────

type Rectangle {.bycopy.} = object
  width*:  int32
  height*: int32

proc nimRectArea*(r: ptr Rectangle): int32 {.vbaExport.} =
  r[].width * r[].height

proc nimRectPerimeter*(r: ptr Rectangle): int32 {.vbaExport.} =
  2 * (r[].width + r[].height)

proc nimMakeRect*(w, h: int32): Rectangle {.vbaExport.} =
  Rectangle(width: w, height: h)

# ── Emit the VBA module ────────────────────────────────────────────────────
generateVbaModule("examples/basic/Basic.bas", dllName = "NimBasic.dll")
