## arrays.nim — nimvba arrays example DLL.
##
## Demonstrates passing arrays between VBA and Nim using idiomatic seq[T].
## No ptr UncheckedArray, no separate count parameter — nimvba handles the
## SAFEARRAY marshalling automatically via the {.vbaExport.} macro.
##
## VBA passes arrays ByRef As Variant; nimvba unpacks them into seq[T].
## When the return type is seq[T], nimvba packs the result back into a
## Variant/SAFEARRAY that VBA receives as a normal array.
##
## Build::
##
##   nim c --app:lib --noMain --gc:orc -d:release ^
##         -o:examples/arrays/NimArrays.dll examples/arrays/arrays.nim

import nimvba
import std/math

setVbaDllName("NimArrays.dll")
nimvbaSetup()

# ── Integer array operations ───────────────────────────────────────────────

proc nimSumInts*(nums: seq[int32]): int32 {.vbaExport.} =
  ## Sum a VBA Long array.
  for x in nums: result += x

proc nimMaxInt*(nums: seq[int32]): int32 {.vbaExport.} =
  ## Return the maximum value in a VBA Long array.
  if nums.len == 0: return 0
  result = nums[0]
  for x in nums:
    if x > result: result = x

proc nimScaleInts*(nums: seq[int32], factor: int32): seq[int32] {.vbaExport.} =
  ## Return a new Long array with every element multiplied by factor.
  result = newSeq[int32](nums.len)
  for i, x in nums: result[i] = x * factor

# ── Double array operations ────────────────────────────────────────────────

proc nimSumDoubles*(nums: seq[float64]): float64 {.vbaExport.} =
  ## Sum a VBA Double array.
  for x in nums: result += x

proc nimMeanDoubles*(nums: seq[float64]): float64 {.vbaExport.} =
  ## Arithmetic mean of a VBA Double array.
  if nums.len == 0: return 0.0
  for x in nums: result += x
  result /= float64(nums.len)

proc nimStddevDoubles*(nums: seq[float64]): float64 {.vbaExport.} =
  ## Population standard deviation of a VBA Double array.
  if nums.len <= 1: return 0.0
  var mean = 0.0
  for x in nums: mean += x
  mean /= float64(nums.len)
  var variance = 0.0
  for x in nums:
    let d = x - mean
    variance += d * d
  sqrt(variance / float64(nums.len))

proc nimDotProduct*(a, b: seq[float64]): float64 {.vbaExport.} =
  ## Dot product of two Double arrays of equal length.
  let n = min(a.len, b.len)
  for i in 0 ..< n: result += a[i] * b[i]

proc nimNormalize*(nums: seq[float64]): seq[float64] {.vbaExport.} =
  ## Return a unit-length copy of nums (divide every element by the L2 norm).
  var norm = 0.0
  for x in nums: norm += x * x
  norm = sqrt(norm)
  result = newSeq[float64](nums.len)
  if norm == 0.0: return
  for i, x in nums: result[i] = x / norm

# ── Excel range round-trip — 2-D array ────────────────────────────────────
# Pass an entire worksheet range; process it; return the modified grid.

proc nimSumColumns*(grid: seq[seq[float64]]): seq[float64] {.vbaExport.} =
  ## For a 2-D range (rows x cols), return a 1-D array of column sums.
  if grid.len == 0: return @[]
  let cols = grid[0].len
  result = newSeq[float64](cols)
  for row in grid:
    for j in 0 ..< min(row.len, cols):
      result[j] += row[j]

proc nimDoubleRange*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Multiply every cell in a 2-D range by 2 and return the modified grid.
  result = grid
  for row in result.mitems:
    for cell in row.mitems: cell *= 2.0

# ── Emit the VBA module ────────────────────────────────────────────────────
generateVbaModule("examples/arrays/Arrays.bas", dllName = "NimArrays.dll")
