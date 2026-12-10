## The mixed-cell test fails without the Cell module, when errorCell always
## stores 2007, or when the callback reads a string without checking its kind.
## toNumber fails if Empty is not 0, a Boolean is not 1 or 0, numeric text is
## left unchanged, or an error code is omitted from the failure.

import std/[assertions, sequtils]
import nimvba/cell

func twiceNumbers(c: Cell): Cell =
  if c.kind == ckNumber:
    numberCell(c.number * 2)
  else:
    c

block mixedCallback:
  let unicodeWithNul = "café\0表🙂"
  let input = [numberCell(1.25), stringCell(unicodeWithNul), booleanCell(true), emptyCell(),
    stringCell(""), errorCell(2007), numberCell(-3.5), errorCell(2042), booleanCell(false),
    stringCell("12")]
  let output = input.map(twiceNumbers)

  doAssert output[0].kind == ckNumber and output[0].number == 2.5, "fractional number doubles"
  doAssert output[1].kind == ckString and output[1].text == unicodeWithNul,
    "Unicode and embedded NUL survive"
  doAssert output[2].kind == ckBoolean and output[2].boolean, "true stays Boolean"
  doAssert output[3].kind == ckEmpty, "Empty stays Empty"
  doAssert output[4].kind == ckString and output[4].text == "", "empty string stays text"
  doAssert output[5].kind == ckError and output[5].errorCode == 2007, "#DIV/0! code survives"
  doAssert output[6].kind == ckNumber and output[6].number == -7.0, "negative number doubles"
  doAssert output[7].kind == ckError and output[7].errorCode == 2042, "#N/A code survives"
  doAssert output[8].kind == ckBoolean and not output[8].boolean, "false stays Boolean"
  doAssert output[9].kind == ckString and output[9].text == "12", "numeric text stays text"
  doAssert input[0].number == 1.25, "callback leaves its input number intact"

block ownedText:
  var source = "a\0表"
  var original = stringCell(source)
  let copied = twiceNumbers(original)
  source[0] = 'b'
  doAssert original.text == "a\0表", "cell owns the constructor's text"
  original.text[0] = 'c'
  doAssert copied.text == "a\0表", "returned cell owns its text"

block defaultCell:
  doAssert default(Cell).kind == ckEmpty, "default cell is Empty"

template valueError(body: untyped): string =
  try:
    discard body
    doAssert false, "expected ValueError"
    ""
  except ValueError as err:
    err.msg

block worksheetNumber:
  doAssert toNumber(numberCell(1.25)) == 1.25
  doAssert toNumber(numberCell(-3.5)) == -3.5
  doAssert toNumber(numberCell(Inf)) == Inf
  doAssert toNumber(emptyCell()) == 0.0
  doAssert toNumber(booleanCell(true)) == 1.0
  doAssert toNumber(booleanCell(false)) == 0.0
  doAssert toNumber(stringCell("1.5")) == 1.5
  doAssert toNumber(stringCell("  -2 ")) == -2.0
  doAssert toNumber(stringCell("1e2")) == 100.0
  doAssert valueError(toNumber(stringCell(" TRUE "))) == "text is not a number"
  doAssert valueError(toNumber(stringCell(""))) == "text is not a number"
  doAssert valueError(toNumber(stringCell("   "))) == "text is not a number"
  doAssert valueError(toNumber(stringCell("1.5x"))) == "text is not a number"
  doAssert valueError(toNumber(stringCell("inf"))) == "text is not a number"
  doAssert valueError(toNumber(stringCell("nan"))) == "text is not a number"
  doAssert valueError(toNumber(errorCell(2042))) == "worksheet error 2042"
