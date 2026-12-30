## Under Wine: counts Nim allocations when reading oleaut32 worksheet arrays.
## Saw fail first: formatting the location on every float32 read exceeded the budget.
## Passing decoded text through stringCell also exceeded the Cell text budget.
## Calling the number proc twice, calling it on an error, skipping Empty, or rounding
## the largest Double before passing it to the proc fails `numberMapCalls`.
## Removing the successful conversion branch skips Empty. Removing error passthrough
## changes the worksheet error code in `numberMapCalls`.
## Raising for words or building a digit string for short decimals exceeds
## `numberMapTextAllocs`'s budget.

import std/[assertions, importutils, sequtils]
import winim/inc/[objbase, windef, winerror]
import nimvba/[cell, marshal]

const
  Rows = 200
  Cols = 10
  TableAllocs = Rows + 1
  StringAllocs = Rows * Cols

proc checkAllocs[T](value: T, expected: int, label: string) =
  privateAccess(AllocStats)
  var input: VARIANT
  write[seq[seq[T]]](addr input, newSeqWith(Rows, newSeqWith(Cols, value)))
  defer:
    doAssert VariantClear(addr input) == 0
  let before = getAllocStats()
  let table = read[seq[seq[T]]](addr input)
  let allocs = (getAllocStats() - before).allocCount
  doAssert table.len == Rows and table[^1].len == Cols
  doAssert allocs == expected,
    label & ": expected " & $expected & " allocations, got " & $allocs

block worksheetReads:
  checkAllocs(1.25, TableAllocs, "float64")
  checkAllocs(1.25'f32, TableAllocs, "float32")
  checkAllocs(42'i32, TableAllocs, "int32")
  checkAllocs(numberCell(1.25), TableAllocs, "Cell number")
  checkAllocs("abc", TableAllocs + StringAllocs, "string")
  checkAllocs(stringCell("abc"), TableAllocs + StringAllocs, "Cell text")

var
  callCount: int
  firstCalls: array[3, float64]

proc observe(x: float64): float64 =
  if callCount < firstCalls.len:
    firstCalls[callCount] = x
  inc callCount
  x

block numberMapCalls:
  privateAccess(AllocStats)
  const largest = cast[float64](0x7FEFFFFFFFFFFFFF'u64)
  var input, dest: VARIANT
  write[seq[seq[Cell]]](
    addr input,
    @[@[numberCell(3), errorCell(ExcelNumError)], @[numberCell(largest), emptyCell()]],
  )
  let before = getAllocStats()
  mapNumbers(addr input, addr dest, observe)
  let allocs = (getAllocStats() - before).allocCount
  doAssert callCount == 3, "the map calls the proc once for each number and Empty"
  doAssert firstCalls == [3.0, largest, 0.0], "callback arguments in storage order"
  doAssert allocs == 0, "the number map allocates no Nim memory: " & $allocs
  let cells = read[seq[seq[Cell]]](addr dest)
  doAssert cells[0][1].kind == ckError and cells[0][1].errorCode == ExcelNumError,
    "worksheet error passes through"
  doAssert cells[1][0].kind == ckNumber and cells[1][0].number == largest,
    "largest Double"
  doAssert VariantClear(addr dest) == 0
  doAssert VariantClear(addr input) == 0

block numberMapTextAllocs:
  privateAccess(AllocStats)
  var excess: seq[string] = @[]
  for (text, accepted) in [
    ("abc", false),
    ("  +0001234567890123.40  ", true),
    ("0.0000000000000000000004", true),
  ]:
    var input, dest: VARIANT
    write[seq[seq[Cell]]](
      addr input, newSeqWith(Rows, newSeqWith(Cols, stringCell(text)))
    )
    defer:
      doAssert VariantClear(addr dest) == 0
      doAssert VariantClear(addr input) == 0
    callCount = 0
    let before = getAllocStats()
    mapNumbers(addr input, addr dest, observe)
    let allocs = (getAllocStats() - before).allocCount
    doAssert callCount == (if accepted: StringAllocs else: 0), text
    if allocs != StringAllocs:
      excess.add text & ": " & $allocs
  doAssert excess.len == 0,
    "one Nim allocation per text cell (" & $StringAllocs & " per map), got " & $excess
