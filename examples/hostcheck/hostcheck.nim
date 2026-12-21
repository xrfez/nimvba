## The exports exercised by the Word host check.

import nimvba

proc hcNumber(a, b: int32): int32 {.vbaFormula, raises: [].} =
  ## Adds two VBA Longs.
  a + b

proc hcText(): string {.vbaExport, raises: [].} =
  ## Returns text containing a non-ASCII character.
  "hello, Jörg"

proc hcList(values: seq[float64]): seq[float64] {.vbaExport, raises: [].} =
  ## Doubles each element of a list.
  result = newSeqOfCap[float64](values.len)
  for value in values:
    result.add 2.0 * value

proc hcTable(): seq[seq[float64]] {.vbaExport, raises: [].} =
  ## Returns a two-by-two table in row order.
  @[@[1.0, 2.0], @[3.0, 4.0]]

proc hcCell(value: Cell): Cell {.vbaMap, raises: [].} =
  ## Reports whether the argument is a Boolean cell.
  booleanCell(value.kind == ckBoolean)

proc hcWriteBack(value: var Cell): int32 {.vbaExport, raises: [].} =
  ## Writes back a number and returns it as a Long.
  value = numberCell(9.0)
  9

proc hcSub() {.vbaExport, raises: [].} =
  ## Exercises a call without a return value.
  discard

proc hcDefault(value: int32; factor = 2'i32): int32 {.vbaExport, raises: [].} =
  ## Multiplies by two when the caller leaves out the factor.
  value * factor

proc hcError() {.vbaExport.} =
  ## Lets the VBA export stub translate a catchable error.
  raise newException(ValueError, "HostCheck raised on purpose")
