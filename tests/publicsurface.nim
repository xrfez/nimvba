## An author's module: the only import is the one in the included file, `import nimvba`.
## `tpublic` checks it. Its procs must compile with that import alone, as a native module and
## as a Windows library (where the stubs are generated), and the names below stay hidden.

include "../examples/mylib/mylib"
include publicnames

template hidden(name: untyped, usable: bool) =
  # `write` is also `system.write` (to a File), so only its use tells.
  static:
    doAssert (astToStr(name) == "write" or not declared(name)) and not usable,
      "`import nimvba` shows " & astToStr(name)

internalNames(hidden)

static:
  # What an author has.
  var cell = emptyCell()
  for made in [booleanCell(true), errorCell(1), numberCell(1), stringCell("a")]:
    cell = made
  doAssert cell.kind == ckString and cell.text == "a"
  doAssert toNumber(numberCell(2)) == 2 and booleanCell(true).boolean
  doAssert errorCell(7).errorCode == 7 and numberCell(3).number == 3
  doAssert [errNull, errDiv0, errValue, errRef, errName, errNum, errNA] == [
    0x800A07D0'i32, 0x800A07D7'i32, 0x800A07DF'i32, 0x800A07E7'i32, 0x800A07ED'i32,
    0x800A07F4'i32, 0x800A07FA'i32,
  ]
  doAssert {ckEmpty, ckNumber, ckBoolean, ckString, ckError}.card ==
    CellKind.high.ord + 1
  doAssert emptyCell() == default(Cell)
  doAssert numberCell(1) != emptyCell()
  doAssert numberCell(1) in @[numberCell(1), emptyCell()]
  doAssert @[errorCell(errNA), emptyCell()] == @[errorCell(errNA), emptyCell()]
  doAssert @[numberCell(1)] != @[numberCell(2)]
  discard tryNumber(numberCell(2))
  doAssert not declared(coerceNumber)
  doAssert not declared(Option)
  block authorEquality:
    func `==`(a, b: Cell): bool =
      a.kind == b.kind

    doAssert numberCell(1) == numberCell(2)
  doAssert compiles(
    block:
      proc f(a: int32) {.vbaExport.} =
        discard

      proc g(c: Cell): Cell {.vbaMap.} =
        c

      proc h(a: int32): int32 {.vbaFormula.} =
        a

  )
