## Under Wine: counts Nim allocations when reading oleaut32 worksheet arrays.
## Saw fail first: formatting the location on every float32 read exceeded the budget.
## Passing decoded text through stringCell also exceeded the Cell text budget.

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
