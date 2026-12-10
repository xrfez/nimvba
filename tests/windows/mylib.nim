## The whole file of the Nim author, as the design shows it: one proc per form. `tmylib`
## builds it as a DLL and calls each stub; `tcodegen` builds it as a library and checks the
## VBA module and the manifest written beside it.
import nimvba
proc addInts*(a, b: int32): int32 {.vbaExport.} =
  ## Adds two whole numbers.                                (i) scalar
  a + b
proc scaleBy*(values: seq[seq[float64]], factor = 2.0): seq[seq[float64]] {.vbaExport.} =
  ## Multiplies every number.                               (ii) numbers in, numbers out
  result = values
  for row in result.mitems:
    for x in row.mitems: x *= factor
proc summarize*(cells: seq[seq[Cell]]): seq[seq[Cell]] {.vbaExport.} =
  ## Counts the numbers; the answer has its own shape.      (iii) cells in, another shape out (D5)
  var n = 0
  for row in cells:
    for c in row:
      if c.kind == ckNumber: inc n
  result.add @[stringCell("numbers"), numberCell(n.float)]
  result.add @[stringCell("rows"), numberCell(cells.len.float)]
proc greet*(name: string): string {.vbaExport.} =
  ## Text in, text out.                                     (iv) text; (vi) a failure raised on purpose
  if name.len == 0: raise newException(ValueError, "name is empty")
  "hello, " & name
proc normalizeRows*(values: var seq[seq[float64]]) {.vbaExport.} =
  ## Rewrites the caller's variable: every row sums to 1.   (v) write-back (D13)
  for row in values.mitems:
    var sum = 0.0
    for x in row: sum += x
    if sum == 0: raise newException(ValueError, "a row sums to zero")
    for x in row.mitems: x /= sum
proc twice*(c: Cell): Cell {.vbaMap.} =
  ## Called once per cell of whatever VBA passes; same shape back (D4). The form for very big ranges.
  if c.kind == ckNumber: numberCell(c.number * 2) else: c
