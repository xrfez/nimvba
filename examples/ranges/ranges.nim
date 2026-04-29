## ranges.nim — Excel range round-trip example.
##
## This example demonstrates the full Excel -> VBA -> Nim -> Excel data path:
##
##   1. In VBA, read a worksheet range into a Variant array.
##   2. Pass it to a Nim DLL function (received as seq[seq[float64]]).
##   3. Nim processes it and returns seq[seq[float64]].
##   4. VBA writes the result back to a worksheet range.
##
## Build (Windows, from project root):
##
##   nim c --app:lib --noMain --gc:orc -d:release ^
##         -o:examples/ranges/NimRanges.dll examples/ranges/ranges.nim
##
## Then import ``Ranges.bas`` and copy ``NimRanges.dll`` to your workbook folder.

import nimvba
import std/math

setVbaDllName("NimRanges.dll")
nimvbaSetup()

# ── 2-D range operations ───────────────────────────────────────────────────
# VBA: Dim data As Variant : data = Range("A1:D10").Value
#      Dim result As Variant : result = nimDoubleAll(data)
#      Range("F1:I10").Value = result

proc nimDoubleAll*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Multiply every cell by 2 and return the modified grid.
  result = grid
  for row in result.mitems:
    for cell in row.mitems: cell *= 2.0

proc nimNormalizeRows*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Normalise each row to sum to 1.0 (divide by row sum).
  result = grid
  for row in result.mitems:
    var s = 0.0
    for x in row: s += x
    if s != 0.0:
      for cell in row.mitems: cell /= s

proc nimColumnMeans*(grid: seq[seq[float64]]): seq[float64] {.vbaExport.} =
  ## Return a 1-D array of column means for a 2-D range.
  if grid.len == 0: return @[]
  let cols = grid[0].len
  result = newSeq[float64](cols)
  for row in grid:
    for j in 0 ..< min(row.len, cols):
      result[j] += row[j]
  for v in result.mitems: v /= float64(grid.len)

proc nimZScore*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## Z-score normalise each column: subtract mean, divide by std dev.
  if grid.len == 0: return @[]
  let rows = grid.len
  let cols = grid[0].len
  result = grid

  for j in 0 ..< cols:
    var sum = 0.0
    for i in 0 ..< rows: sum += grid[i][j]
    let mean = sum / float64(rows)

    var variance = 0.0
    for i in 0 ..< rows:
      let d = grid[i][j] - mean
      variance += d * d
    let stddev = sqrt(variance / float64(rows))

    for i in 0 ..< rows:
      result[i][j] = if stddev == 0.0: 0.0
                     else: (grid[i][j] - mean) / stddev

# ── Emit the VBA module ────────────────────────────────────────────────────
generateVbaModule("examples/ranges/Ranges.bas", dllName = "NimRanges.dll")
