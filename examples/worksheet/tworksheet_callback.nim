## Removing the ckNumber guard from doubleNumber fails on the text cell.

import std/assertions
import nimvba/cell

from worksheet_cells import doubleNumber

block worksheetCallback:
  let number = doubleNumber(numberCell(-3.25))
  doAssert number.kind == ckNumber and number.number == -6.5, "doubles a worksheet number"

  let text = doubleNumber(stringCell("007"))
  doAssert text.kind == ckString and text.text == "007", "preserves numeric-looking text"

  let boolean = doubleNumber(booleanCell(false))
  doAssert boolean.kind == ckBoolean and not boolean.boolean, "preserves False"

  doAssert doubleNumber(emptyCell()).kind == ckEmpty, "preserves Empty"

  let error = doubleNumber(errorCell(-2146826246'i32))
  doAssert error.kind == ckError and error.errorCode == -2146826246'i32, "preserves the #N/A code"
