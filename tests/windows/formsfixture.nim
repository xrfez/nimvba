## The DLL `tforms` builds and calls. Every `ExportType` stands here in each place it may:
## a parameter, a `var` parameter and a result, as a scalar, a list and a table. A `var`
## parameter stands only on a list, a table or a `Cell`. The other procs are the failure
## cases `tforms` calls. It finds each stub through the manifest written beside the DLL and
## fails, naming the type and the form, when one is missing.
import std/strutils
import nimvba/[cell, exports]
import formsmore

type
  Id = distinct int64
  Grid = seq[seq[float64]]
  Value = Cell

proc show(c: Cell): string =
  case c.kind
  of ckEmpty:
    "empty"
  of ckNumber:
    $c.number
  of ckBoolean:
    $c.boolean
  of ckString:
    "'" & c.text & "'"
  of ckError:
    "error " & $c.errorCode

proc sumList(a: seq[float64]): float64 {.vbaExport.} =
  for x in a:
    result += x

proc sumTable(a: seq[seq[float64]]): float64 {.vbaExport.} =
  for row in a:
    for x in row:
      result += x

proc tableShape(a: Grid): string {.vbaExport.} =
  $a.len & "x" & $(if a.len > 0: a[0].len else: 0)

proc cellText(a: Value): string {.vbaExport.} =
  show(a)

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

proc lists(
    a: seq[int16],
    b: seq[int32],
    c: seq[int64],
    d: seq[int],
    e: seq[uint8],
    f: seq[float32],
    g: seq[bool],
    h: seq[string],
    i: seq[Cell],
): string {.vbaExport.} =
  var cells: seq[string]
  for x in i:
    cells.add show(x)
  $a & $b & $c & $d & $e & $f & $g & $h & "@[" & cells.join(", ") & "]"

proc tables(
    a: seq[seq[int16]],
    b: seq[seq[int32]],
    c: seq[seq[int64]],
    d: seq[seq[int]],
    e: seq[seq[uint8]],
    f: seq[seq[float32]],
    g: seq[seq[bool]],
    h: seq[seq[string]],
): string {.vbaExport.} =
  $a & $b & $c & $d & $e & $f & $g & $h

proc mixed(a: int32, b: seq[float64], c: string): string {.vbaExport.} =
  $a & " " & $b & " " & c

proc grow(a: int32): seq[seq[Cell]] {.vbaExport.} =
  for i in 1 .. a:
    result.add @[stringCell("row"), numberCell(float64(i)), emptyCell()]

proc numbersOut(): seq[seq[float64]] {.vbaExport.} =
  @[@[1.5, 2.0], @[3.0, -4.0]]

proc noRows(): seq[seq[float64]] {.vbaExport.} =
  @[]

proc listOut(): seq[int32] {.vbaExport.} =
  @[1'i32, 2, 3]

proc textsOut(): seq[string] {.vbaExport.} =
  @["a", "Jörg", ""]

proc flagsOut(): seq[seq[bool]] {.vbaExport.} =
  @[@[true], @[false]]

proc idsOut(): seq[Id] {.vbaExport.} =
  @[Id(5), Id(-6)]

proc cellOut(a: int32): Cell {.vbaExport.} =
  if a == 0:
    errorCell(-2146826281'i32)
  else:
    stringCell("cell " & $a)

proc echoTable(a: seq[seq[Cell]]): seq[seq[Cell]] {.vbaExport.} =
  a

proc ragged(): seq[seq[float64]] {.vbaExport.} =
  @[@[1.0, 2.0], @[3.0]]

proc inexact(): seq[int64] {.vbaExport.} =
  @[1'i64, (1'i64 shl 53) + 1]

proc badTexts(): seq[string] {.vbaExport.} =
  @["ok", "a\xffb"]

proc normalizeRows(values: var seq[seq[float64]]) {.vbaExport.} =
  for row in values.mitems:
    var sum = 0.0
    for x in row:
      sum += x
    if sum == 0:
      raise newException(ValueError, "a row sums to zero")
    for x in row.mitems:
      x /= sum

proc appendRow(a: var seq[seq[Cell]], b: string) {.vbaExport.} =
  a.add @[stringCell(b), numberCell(float64(a.len + 1))]

proc setCell(a: var Cell) {.vbaExport.} =
  a =
    if a.kind == ckNumber:
      numberCell(a.number + 1)
    else:
      stringCell("was " & show(a))

proc growBoth(a: var seq[float64], b: var seq[seq[Cell]]) {.vbaExport.} =
  a.add 1.0
  b.add @[stringCell("new")]

proc raiseAfter(a: var seq[float64]) {.vbaExport.} =
  a.add 1.0
  raise newException(IOError, "changed my mind")

proc defectAfter(a: var seq[float64]) {.vbaExport.} =
  a.add 1.0
  discard a[a.len + 5]

proc idsBack(a: var seq[Id]) {.vbaExport.} =
  for x in a.mitems:
    x = Id(int64(x) * 2)

proc takeAll(a: var seq[float64]): int32 {.vbaExport.} =
  result = int32(a.len)
  a = @[]

proc raggedBack(a: var seq[seq[float64]]) {.vbaExport.} =
  a.add @[1.0, 2.0, 3.0]

proc scaleBy(values: seq[seq[float64]], factor = 2.0): seq[seq[float64]] {.vbaExport.} =
  result = values
  for row in result.mitems:
    for x in row.mitems:
      x *= factor

proc defaults(
    a = "say \"hi\"",
    b = true,
    c: int16 = -3,
    d: float32 = 0.1,
    e = 1e300,
    f: uint8 = 255,
    g = 9007199254740992'i64,
    h = 1.5,
    i = false,
): string {.vbaExport.} =
  a & " " & $b & " " & $c & " " & $d & " " & $e & " " & $f & " " & $g & " " & $h & " " &
    $i

proc twice(c: Cell): Cell {.vbaMap, cdecl.} =
  ## Called once per cell of whatever VBA passes; same shape back (D4).
  if c.kind == ckNumber:
    numberCell(c.number * 2)
  else:
    c

proc doubled(x: float64): float64 {.vbaMap, inline.} =
  x * 2

proc inverse(x: float): float {.vbaMap.} =
  1 / x

proc boomAt(c: Cell): Cell {.vbaMap.} =
  if c.kind == ckString and c.text == "boom":
    raise newException(ValueError, "boom")
  c

proc defectAt(x: float64): float64 {.vbaMap.} =
  let small = @[1.0]
  small[int(x)]

func badCell(c: Cell): Cell {.vbaMap.} =
  stringCell("a\xffb")

proc texts(a: string, b: seq[string]): seq[string] {.vbaExport.} =
  @[a] & b

proc varLists(
    a: var seq[int16],
    b: var seq[int32],
    c: var seq[int64],
    d: var seq[int],
    e: var seq[uint8],
    f: var seq[float32],
    g: var seq[bool],
    h: var seq[string],
    i: var seq[Cell],
) {.vbaExport.} =
  discard

proc varTables(
    a: var seq[seq[int16]],
    b: var seq[seq[int32]],
    c: var seq[seq[int64]],
    d: var seq[seq[int]],
    e: var seq[seq[uint8]],
    f: var seq[seq[float32]],
    g: var seq[seq[bool]],
    h: var seq[seq[string]],
) {.vbaExport.} =
  discard

proc int16Out(): int16 {.vbaExport.} =
  1'i16

proc intOut(a: int): int {.vbaExport.} =
  a

proc uint8Out(): uint8 {.vbaExport.} =
  1'u8

proc float32Out(): float32 {.vbaExport.} =
  1.0'f32

proc boolOut(): bool {.vbaExport.} =
  true

proc int16ListOut(): seq[int16] {.vbaExport.} =
  @[1'i16]

proc intListOut(): seq[int] {.vbaExport.} =
  @[1]

proc uint8ListOut(): seq[uint8] {.vbaExport.} =
  @[1'u8]

proc float32ListOut(): seq[float32] {.vbaExport.} =
  @[1.0'f32]

proc float64ListOut(): seq[float64] {.vbaExport.} =
  @[1.0]

proc boolListOut(): seq[bool] {.vbaExport.} =
  @[true]

proc cellListOut(): seq[Cell] {.vbaExport.} =
  @[emptyCell()]

proc int16TableOut(): seq[seq[int16]] {.vbaExport.} =
  @[@[1'i16]]

proc int32TableOut(): seq[seq[int32]] {.vbaExport.} =
  @[@[1'i32]]

proc int64TableOut(): seq[seq[int64]] {.vbaExport.} =
  @[@[1'i64]]

proc intTableOut(): seq[seq[int]] {.vbaExport.} =
  @[@[1]]

proc uint8TableOut(): seq[seq[uint8]] {.vbaExport.} =
  @[@[1'u8]]

proc float32TableOut(): seq[seq[float32]] {.vbaExport.} =
  @[@[1.0'f32]]

proc stringTableOut(): seq[seq[string]] {.vbaExport.} =
  @[@["a"]]
