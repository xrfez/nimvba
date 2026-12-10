## The DLL `tforms` builds and calls: one `{.vbaExport.}` proc per form and failure case it
## checks. `tforms` finds each stub through the manifest written beside the DLL.
import std/strutils
import nimvba/[cell, exports]

type
  Id = distinct int64
  Grid = seq[seq[float64]]
  Value = Cell

proc show(c: Cell): string =
  case c.kind
  of ckEmpty: "empty"
  of ckNumber: $c.number
  of ckBoolean: $c.boolean
  of ckString: "'" & c.text & "'"
  of ckError: "error " & $c.errorCode

proc sumList(a: seq[float64]): float64 {.vbaExport.} =
  for x in a:
    result += x

proc sumTable(a: seq[seq[float64]]): float64 {.vbaExport.} =
  for row in a:
    for x in row:
      result += x

proc tableShape(a: Grid): string {.vbaExport.} =
  $a.len & "x" & $(if a.len > 0: a[0].len else: 0)

proc cellText(a: Value): string {.vbaExport.} = show(a)

proc cellTable(a: seq[seq[Cell]]): string {.vbaExport.} =
  var rows: seq[string]
  for row in a:
    var line: seq[string]
    for c in row:
      line.add show(c)
    rows.add line.join(",")
  rows.join(";")

proc idSum(a: seq[Id]): int64 {.vbaExport.} =
  for x in a:
    result += int64(x)

proc lists(a: seq[int16]; b: seq[int32]; c: seq[int64]; d: seq[int]; e: seq[uint8];
    f: seq[float32]; g: seq[bool]; h: seq[string]; i: seq[Cell]): string {.vbaExport.} =
  var cells: seq[string]
  for x in i:
    cells.add show(x)
  $a & $b & $c & $d & $e & $f & $g & $h & "@[" & cells.join(", ") & "]"

proc tables(a: seq[seq[int16]]; b: seq[seq[int32]]; c: seq[seq[int64]]; d: seq[seq[int]];
    e: seq[seq[uint8]]; f: seq[seq[float32]]; g: seq[seq[bool]];
    h: seq[seq[string]]): string {.vbaExport.} =
  $a & $b & $c & $d & $e & $f & $g & $h

proc mixed(a: int32; b: seq[float64]; c: string): string {.vbaExport.} =
  $a & " " & $b & " " & c

proc grow(a: int32): seq[seq[Cell]] {.vbaExport.} =
  for i in 1 .. a:
    result.add @[stringCell("row"), numberCell(float64(i)), emptyCell()]

proc numbersOut(): seq[seq[float64]] {.vbaExport.} = @[@[1.5, 2.0], @[3.0, -4.0]]
proc noRows(): seq[seq[float64]] {.vbaExport.} = @[]
proc listOut(): seq[int32] {.vbaExport.} = @[1'i32, 2, 3]
proc textsOut(): seq[string] {.vbaExport.} = @["a", "Jörg", ""]
proc flagsOut(): seq[seq[bool]] {.vbaExport.} = @[@[true], @[false]]
proc idsOut(): seq[Id] {.vbaExport.} = @[Id(5), Id(-6)]
proc cellOut(a: int32): Cell {.vbaExport.} =
  if a == 0: errorCell(-2146826281'i32) else: stringCell("cell " & $a)

proc echoTable(a: seq[seq[Cell]]): seq[seq[Cell]] {.vbaExport.} = a
proc ragged(): seq[seq[float64]] {.vbaExport.} = @[@[1.0, 2.0], @[3.0]]
proc inexact(): seq[int64] {.vbaExport.} = @[1'i64, (1'i64 shl 53) + 1]
proc badTexts(): seq[string] {.vbaExport.} = @["ok", "a\xffb"]
