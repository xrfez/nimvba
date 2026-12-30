## The `Accept` library of the Excel acceptance kit: the comparing runs here, in its own DLL,
## where it is tested, and the runner's VBA only passes on what Excel produced.
##
## Built as `Accept.dll`, and as `AcceptNext.dll` with `-d:acceptNext`, which differs only in
## what `version` returns. `-d:acceptCommit=<commit>` names the kit's commit in `kit`.
import std/[algorithm, monotimes, os, sequtils, strutils]
from winim/inc/objbase import VT_VARIANT, VARIANT, SafeArrayDestroy, VariantClear
from nimvba/marshal {.all.} import freshArray, mapCells, mapNumbers, read, write
import nimvba
# `{.all.}`: the list is private to the module, and the kit checks the list itself.
from nimvba/excelnames {.all.} import excelFunctionNames
import rows

const acceptCommit {.strdefine.} = "unknown"

proc check*(
    id: string, got: seq[seq[Cell]], folder: string, rowSeconds, markSeconds: float64
): seq[string] {.vbaExport.} =
  ## Judges what row `id` put into `got`: `ok`, `FAIL` or `fact`, then a detail line.
  ## `folder` is the workbook's folder; the seconds are the row's and the ones it marked.
  var oneDrive: seq[string]
  for name in ["OneDrive", "OneDriveCommercial", "OneDriveConsumer"]:
    let f = getEnv(name)
    if f.len > 0:
      oneDrive.add f
  let v = verdict(id, got, folder, rowSeconds, markSeconds, oneDrive)
  @[v.status, v.detail]

proc digest*(id: string, values: seq[seq[float64]]): seq[string] {.vbaExport.} =
  ## Compares a 200,000 x 96 table with row `id` without building a table of cells:
  ## `digest`, `id`, the count of wrong cells and the first difference.
  digestOf(id, values)

proc sample*(): seq[seq[float64]] {.vbaExport.} =
  ## 10 rows of 4 numbers, 10 r + c at row r and column c.
  for r in 1 .. 10:
    result.add @[
      float64(10 * r + 1), float64(10 * r + 2), float64(10 * r + 3), float64(10 * r + 4)
    ]

proc zeroRows*(): seq[seq[float64]] {.vbaExport.} =
  ## A table of no rows.
  @[]

proc oneRow*(): seq[seq[float64]] {.vbaExport.} =
  ## A table of one row: 1, 2, 3.
  @[@[1.0, 2.0, 3.0]]

proc rowMedians*(table: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  ## The median of each row, as a table of one column. Raises ValueError for a row
  ## with no columns. A table with no rows gives an empty table.
  result = newSeq[seq[float64]](table.len)
  for i, row in table:
    if row.len == 0:
      raise newException(ValueError, "each row must have at least one column")
    let values = sorted(row)
    let mid = values.len div 2
    result[i] =
      if values.len mod 2 == 1:
        @[values[mid]]
      else:
        @[(values[mid - 1] + values[mid]) / 2]

proc big*(rows, columns: int32): seq[seq[float64]] {.vbaExport.} =
  ## `rows` x `columns` numbers, `bigValue(r, c)` at row r and column c.
  result = newSeq[seq[float64]](rows)
  for r in 0 ..< int(rows):
    var line = newSeq[float64](columns)
    for c in 0 ..< int(columns):
      line[c] = bigValue(r + 1, c + 1)
    result[r] = line

proc cost*(rows, columns: int32): string {.vbaExport, raises: [].} =
  ## Reports monotonic wall-clock nanoseconds per cell inside the DLL.
  ## Accepts 1 to 20,000 rows and 1 to 96 columns. Returns an error line on failure.
  if rows notin 1 .. 20_000 or columns notin 1 .. 96:
    result = "cost needs 1 to 20000 rows and 1 to 96 columns"
  else:
    try:
      let cellCount = float64(rows * columns)
      var line = "ns per cell: wall clock, "
      var started = getMonoTime().ticks
      template record(label: string) =
        let elapsed = getMonoTime().ticks - started
        line.add label & "=" & formatFloat(float64(elapsed) / cellCount, ffDecimal, 2)

      let arrayResult = freshArray(VT_VARIANT, 2, int(rows), int(columns))
      let allocated = getMonoTime().ticks
      discard SafeArrayDestroy(arrayResult)
      let freed = getMonoTime().ticks
      line.add "allocate=" &
        formatFloat(float64(allocated - started) / cellCount, ffDecimal, 2)
      line.add ", free=" &
        formatFloat(float64(freed - allocated) / cellCount, ffDecimal, 2)

      block:
        let values = newSeqWith(int(rows), newSeqWith(int(columns), "12.5"))
        var text: VARIANT
        defer:
          discard VariantClear(addr text)
        started = getMonoTime().ticks
        write(addr text, values)
        record(", write text")
        started = getMonoTime().ticks
        let decoded = read[seq[seq[string]]](addr text)
        record(", read text")
        discard decoded
        var mapped: VARIANT
        defer:
          discard VariantClear(addr mapped)
        started = getMonoTime().ticks
        # The map API also accepts raising callbacks. These callbacks have no effects.
        {.cast(raises: [CatchableError]).}:
          mapNumbers(
            addr text,
            addr mapped,
            proc(x: float64): float64 {.raises: [].} =
              x * 3,
          )
        record(", map numbers stored as text")

      block:
        let values = newSeqWith(int(rows), newSeqWith(int(columns), numberCell(12.5)))
        var numbers, mapped: VARIANT
        defer:
          discard VariantClear(addr mapped)
          discard VariantClear(addr numbers)
        write(addr numbers, values)
        started = getMonoTime().ticks
        {.cast(raises: [CatchableError]).}:
          mapNumbers(
            addr numbers,
            addr mapped,
            proc(x: float64): float64 {.raises: [].} =
              x * 3,
          )
        record(", map plain numbers")

      block:
        let values = newSeqWith(int(rows), newSeqWith(int(columns), "café"))
        var words, mapped: VARIANT
        defer:
          discard VariantClear(addr mapped)
          discard VariantClear(addr words)
        write(addr words, values)
        started = getMonoTime().ticks
        {.cast(raises: [CatchableError]).}:
          mapCells(
            addr words,
            addr mapped,
            proc(c: Cell): Cell {.raises: [].} =
              stringCell(c.text.toUpperAscii()),
          )
        record(", map words")
      result = line
    except CatchableError as err:
      result = "cost: " & err.msg

proc pair*(a, b: var seq[seq[float64]]) {.vbaExport.} =
  ## Adds 1 to every number of `a` and multiplies every number of `b` by 10. Passed the same
  ## variable twice, the variable ends as `b`'s replacement.
  for line in a.mitems:
    for x in line.mitems:
      x += 1
  for line in b.mitems:
    for x in line.mitems:
      x *= 10

proc addLongs*(a, b: int32): int32 {.vbaExport.} =
  ## Adds two whole numbers: `MyLib`'s `addInts` as a VBA-only function, which the kit
  ## times against it.
  a + b

# Five words the generated module itself uses as syntax or a statement, which Excel accepts
# as names: each names one function here and the parameter of another.

proc alias*(step: int32): int32 {.vbaExport.} =
  ## `step` plus 1.
  step + 1

proc error*(alias: int32): int32 {.vbaExport.} =
  ## `alias` plus 2.
  alias + 2

proc lib*(error: int32): int32 {.vbaExport.} =
  ## `error` plus 3.
  error + 3

proc ptrsafe*(lib: int32): int32 {.vbaExport.} =
  ## `lib` plus 4.
  lib + 4

proc step*(ptrsafe: int32): int32 {.vbaExport.} =
  ## `ptrsafe` plus 5.
  ptrsafe + 5

const
  fromAddress = 0x4'u32 # GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS
  unchangedRefCount = 0x2'u32 # GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT

proc getModuleHandleExW(
  flags: uint32, address: pointer, module: var pointer
): int32 {.stdcall, dynlib: "kernel32.dll", importc: "GetModuleHandleExW".}

proc getModuleFileNameW(
  module: pointer, buffer: WideCString, size: uint32
): uint32 {.stdcall, dynlib: "kernel32.dll", importc: "GetModuleFileNameW".}

proc anchor() {.nimcall.} =
  discard

proc where*(): string {.vbaExport.} =
  ## The full path of the DLL this code runs in.
  var module: pointer = nil
  if getModuleHandleExW(fromAddress or unchangedRefCount, cast[pointer](anchor), module) ==
      0:
    raise newException(OSError, "GetModuleHandleExW failed")
  var buffer = newSeq[Utf16Char](32_768)
  let n =
    getModuleFileNameW(module, cast[WideCString](addr buffer[0]), uint32(buffer.len))
  if n == 0 or n >= uint32(buffer.len):
    raise newException(OSError, "GetModuleFileNameW failed")
  $cast[WideCString](addr buffer[0])

proc kit*(): string {.vbaExport.} =
  ## The kit's commit and when this DLL was built.
  "commit " & acceptCommit & ", built " & CompileDate & " " & CompileTime

proc version*(): string {.vbaExport.} =
  ## `first`, or `next` from the DLL built with `-d:acceptNext`.
  when defined(acceptNext): "next" else: "first"

# `version` stays VBA only: the rows that call it from the macro keep the wrapper they ran
# in earlier sittings, and `build` gives the same answer to a cell.
proc build*(): string {.vbaFormula.} =
  ## What `version` returns, for a cell: `first`, or `next` from the `-d:acceptNext` build.
  version()

proc acceptTwice*(x: float64): float64 {.vbaMap.} =
  ## Twice `x`. A text cell is a number only when it is a plain decimal; any other text, and
  ## a plain decimal too large for a double, is `#VALUE!` in that cell, and a result that is
  ## not finite is `#NUM!`.
  x * 2

proc excelNames*(): seq[string] {.vbaExport.} =
  ## The library's list of the names of Excel's worksheet functions.
  @excelFunctionNames

const xlmFunctionNames = staticRead("xlmnames.txt").strip.splitLines
  ## The Excel 4.0 macro function names in `xlmnames.txt`, one per line.

proc xlmNames*(): seq[string] {.vbaExport.} =
  ## The names in `xlmnames.txt`. The last row, `j-xlm`, tries every one after z-swap
  ## and reports three groups: refused on write, accepted and what the cell showed, and
  ## free. The list includes `step`, which a cell formula refuses.
  @xlmFunctionNames

proc texts*(): seq[seq[Cell]] {.vbaExport.} =
  ## The fourteen texts of the f-text row, one column, written as values into S1:S14.
  for s in kitTexts:
    result.add @[stringCell(s)]

proc specials*(): seq[seq[float64]] {.vbaFormula.} =
  ## One row: not-a-number, positive infinity and negative infinity.
  @[@[NaN, Inf, NegInf]]
