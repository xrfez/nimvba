## Six procs, one per form: scalars, a table of numbers, a table of cells with a result of
## another shape, text, write-back and a per-cell proc. `README.md` beside this file says how to
## build it and use it from Excel.
import nimvba
proc addInts*(a, b: int32): int32 {.vbaFormula.} =
  ## Adds two whole numbers.
  a + b

proc scaleBy*(
    values: seq[seq[float64]], factor = 2.0
): seq[seq[float64]] {.vbaFormula.} =
  ## Multiplies every number.
  result = values
  for row in result.mitems:
    for x in row.mitems:
      x *= factor

proc summarize*(cells: seq[seq[Cell]]): seq[seq[Cell]] {.vbaFormula.} =
  ## Counts the numbers; the answer has its own shape.
  var n = 0
  for row in cells:
    for c in row:
      if c.kind == ckNumber:
        inc n
  result.add @[stringCell("numbers"), numberCell(n.float)]
  result.add @[stringCell("rows"), numberCell(cells.len.float)]

proc greet*(name: string): string {.vbaExport.} =
  ## Text in, text out.
  if name.len == 0:
    raise newException(ValueError, "name is empty")
  "hello, " & name

proc normalizeRows*(values: var seq[seq[float64]]) {.vbaExport.} =
  ## Rewrites the caller's variable: every row sums to 1.
  for row in values.mitems:
    var sum = 0.0
    for x in row:
      sum += x
    if sum == 0:
      raise newException(ValueError, "a row sums to zero")
    for x in row.mitems:
      x /= sum

proc twice*(c: Cell): Cell {.vbaMap.} =
  ## Called once per cell of whatever VBA passes; same shape back. The form for very big ranges.
  if c.kind == ckNumber:
    numberCell(c.number * 2)
  else:
    c
