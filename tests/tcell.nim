## The mixed-cell test fails without the Cell module, when errorCell always
## stores errDiv0, or when the callback reads a string without checking its kind.
## toNumber fails if Empty is not 0, a Boolean is not 1 or 0, numeric text is
## left unchanged, or an error code is omitted from the failure. plainDecimal
## failed with "1_000" giving 1000.0 under the old parseFloat-only rule, and
## nonFinite failed with Inf passing through while the finite check was removed.
## exactText failed with "1." & 500 twos giving 1.22e-7, and "1e" & 19 nines
## giving 0.0, while the text branch called parseFloat. The too-large refusal
## failed with Inf returned once that check was removed.
## Widening the fast conversion to 16 digits or 23 places fails decimalBoundaries
## with "995312476854968.3" or "0.00000000000000000000004".
## Without Cell equality, cellEquality does not compile. Without the kind
## comparison, it reports that different kinds compare equal.
## Without the conversion result check, tryWorksheetNumber gets a value for a
## non-finite number.

import std/[assertions, options, sequtils, strutils]
import nimvba/cell

static:
  doAssert not declared(coerceNumber)
  doAssert not declared(NumberFault)

func twiceNumbers(c: Cell): Cell =
  if c.kind == ckNumber:
    numberCell(c.number * 2)
  else:
    c

block mixedCallback:
  let unicodeWithNul = "café\0表🙂"
  let input = [
    numberCell(1.25),
    stringCell(unicodeWithNul),
    booleanCell(true),
    emptyCell(),
    stringCell(""),
    errorCell(errDiv0),
    numberCell(-3.5),
    errorCell(errNA),
    booleanCell(false),
    stringCell("12"),
  ]
  let output = input.map(twiceNumbers)

  doAssert output[0].kind == ckNumber and output[0].number == 2.5,
    "fractional number doubles"
  doAssert output[1].kind == ckString and output[1].text == unicodeWithNul,
    "Unicode and embedded NUL survive"
  doAssert output[2].kind == ckBoolean and output[2].boolean, "true stays Boolean"
  doAssert output[3].kind == ckEmpty, "Empty stays Empty"
  doAssert output[4].kind == ckString and output[4].text == "",
    "empty string stays text"
  doAssert output[5].kind == ckError and output[5].errorCode == errDiv0,
    "#DIV/0! code survives"
  doAssert output[6].kind == ckNumber and output[6].number == -7.0,
    "negative number doubles"
  doAssert output[7].kind == ckError and output[7].errorCode == errNA,
    "#N/A code survives"
  doAssert output[8].kind == ckBoolean and not output[8].boolean, "false stays Boolean"
  doAssert output[9].kind == ckString and output[9].text == "12",
    "numeric text stays text"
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

block cellEquality:
  for cell in [
    emptyCell(),
    numberCell(1.5),
    numberCell(Inf),
    booleanCell(true),
    stringCell("a\0b"),
    errorCell(errNA),
  ]:
    doAssert cell == cell, "equal " & $cell.kind & " cells"
  doAssert emptyCell() != booleanCell(false), "different kinds are unequal"
  doAssert stringCell("") != emptyCell()
  doAssert numberCell(0.0) == numberCell(-0.0)
  doAssert numberCell(1.5) != numberCell(2.5)
  doAssert numberCell(Inf) != numberCell(NegInf)
  let nanCell = numberCell(NaN)
  doAssert nanCell != nanCell
  doAssert booleanCell(true) != booleanCell(false)
  doAssert stringCell("a\0b") != stringCell("a\0c")
  doAssert errorCell(errNA) != errorCell(errNA and 0xFFFF)

template valueError(body: untyped): string =
  try:
    discard body
    "no ValueError"
  except ValueError as err:
    err.msg

block worksheetNumber:
  doAssert toNumber(numberCell(1.25)) == 1.25
  doAssert toNumber(numberCell(-3.5)) == -3.5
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
  doAssert valueError(toNumber(errorCell(errNA))) == "worksheet error " & $errNA

block plainDecimal:
  for (text, number) in [
    ("1.5", 1.5),
    ("+3", 3.0),
    ("-2", -2.0),
    ("007", 7.0),
    ("1.", 1.0),
    ("5.", 5.0),
    (".5", 0.5),
    ("+.5", 0.5),
    ("-.5", -0.5),
    ("1e5", 100000.0),
    ("1E+2", 100.0),
    ("2.5e-1", 0.25),
    ("   12   ", 12.0),
    ("1e-400", 0.0),
  ]:
    doAssert toNumber(stringCell(text)) == number, text
  for text in [
    "1,000",
    "$5",
    "50%",
    "1/2/2020",
    "1_000",
    "(5)",
    "\t5",
    "5\t",
    "0x10",
    "inf",
    "-inf",
    "nan",
    "Infinity",
    ".",
    "-",
    "+",
    "+.",
    "e5",
    ".e5",
    "1e",
    "1e+",
    "1e5.0",
    "--1",
    "+-1",
    "1 2",
    "- 1",
    "1.2.3",
    "1 e5",
    "\0" & "1",
    "1\0",
    "\u00a05",
  ]:
    doAssert valueError(toNumber(stringCell(text))) == "text is not a number", text

block nonFinite:
  for number in [Inf, NegInf, NaN]:
    doAssert valueError(toNumber(numberCell(number))) == "the number is not finite"
  for text in ["1e400", "-1e400", "  1e309 "]:
    doAssert valueError(toNumber(stringCell(text))) ==
      "text is a number too large for a cell"

func bits(v: float64): uint64 =
  cast[uint64](v)

block tryWorksheetNumber:
  for (cell, expected) in [
    (emptyCell(), 0.0),
    (numberCell(1.5), 1.5),
    (numberCell(-0.0), -0.0),
    (booleanCell(true), 1.0),
    (booleanCell(false), 0.0),
    (stringCell(" -1.5e3 "), -1500.0),
    (stringCell("1e-400"), 0.0),
  ]:
    let number = cell.tryNumber
    doAssert number.isSome, "worksheet number for " & $cell.kind
    doAssert bits(number.get) == bits(expected), "exact result for " & $cell.kind
  for cell in [
    numberCell(Inf),
    numberCell(NegInf),
    numberCell(NaN),
    stringCell(""),
    stringCell("1.5x"),
    stringCell("1e400"),
    errorCell(errNA),
  ]:
    doAssert cell.tryNumber.isNone, "no worksheet number for " & $cell.kind

block decimalBoundaries:
  for (text, number) in [
    ("0.1", 0.1),
    ("12345678901234.5", 12345678901234.5),
    ("0001234567890123.40", 1234567890123.4),
    ("995312476854968.3", 995312476854968.2),
    ("000995312476854968.3", 995312476854968.2),
    ("00099531247685496.80", 99531247685496.8),
    ("0.0000000000000000000004", 4e-22),
    ("0.00000000000000000000004", 4e-23),
    ("-0." & '0'.repeat(40), -0.0),
  ]:
    doAssert bits(toNumber(stringCell(text))) == bits(number), text
  let tooLarge = '9'.repeat(400)
  doAssert valueError(toNumber(stringCell(tooLarge))) ==
    "text is a number too large for a cell", "400-digit number"

block exactText:
  # Section 1 of the readers' step-back: each text and the value the exact
  # conversion must return. parseFloat got these wrong or refused a valid one.
  doAssert valueError(toNumber(stringCell("1e" & '9'.repeat(19)))) ==
    "text is a number too large for a cell"
  doAssert toNumber(stringCell("1." & '2'.repeat(500))) == 1.2222222222222223
  doAssert valueError(toNumber(stringCell("18446744073709551616e1000"))) ==
    "text is a number too large for a cell"
  doAssert toNumber(stringCell("1" & '0'.repeat(700) & "e-700")) == 1.0
  doAssert toNumber(stringCell("1e0001")) == 10.0
  doAssert toNumber(stringCell("0e" & '9'.repeat(30))) == 0.0
  doAssert toNumber(stringCell("0." & '0'.repeat(400) & "1e401")) == 1.0
  doAssert bits(toNumber(stringCell("9007199254740993"))) == bits(9007199254740992.0)
  doAssert toNumber(stringCell("1.7976931348623158079e308")) == 1.7976931348623157e308
  const dblMaxMid =
    "179769313486231580793728971405303415079934132710037826936173778980444968292764750946649017" &
    "977587207096330286416692887910946555547851940402630657488671505820681908902000708383676273" &
    "854845817711531764475730270069855571366959622842914819860834936475292719074168444365510704" &
    "342711559699508093042880177904174497792"
  doAssert valueError(toNumber(stringCell(dblMaxMid))) ==
    "text is a number too large for a cell"
  # The printed half is slightly above the true tie, so it rounds up.
  doAssert bits(toNumber(stringCell("2.4703282292062328e-324"))) == 1'u64
  doAssert bits(toNumber(stringCell("-0.0"))) == bits(-0.0)
  doAssert bits(toNumber(stringCell("-0"))) == bits(-0.0)
  doAssert valueError(toNumber(stringCell("1" & '0'.repeat(600)))) ==
    "text is a number too large for a cell"

when defined(linux):
  import std/random
  proc cStrtod(
    s: cstring, endp: ptr cstring
  ): cdouble {.importc: "strtod", header: "<stdlib.h>".}

  proc setlocale(
    cat: cint, loc: cstring
  ): cstring {.importc: "setlocale", header: "<locale.h>".}

  {.
    emit: """
  #include <math.h>
  #include <stdio.h>
  static void midstr(double a, double b, char* buf, int n) {
    long double m = ((long double)a + (long double)b) / 2.0L;
    snprintf(buf, (size_t)n, "%.1100Le", m);
  }
  static double upOf(double a) { return nextafter(a, 1.0/0.0); }
  """
  .}
  proc midstr(a, b: cdouble, buf: cstring, n: cint) {.importc, nodecl.}
  proc nextup(a: cdouble): cdouble {.importc: "upOf", nodecl.}

  proc digitsOf(r: var Rand, n: int): string =
    result = newString(n)
    for i in 0 ..< n:
      result[i] = char(ord('0') + r.rand(9))

  proc randomPlain(r: var Rand): string =
    case r.rand(4)
    of 0:
      result.add '-'
    of 1:
      result.add '+'
    else:
      discard
    let shape = r.rand(4)
    if shape == 0:
      result.add digitsOf(r, r.rand(1 .. 12))
      if r.rand(1) == 0:
        result.add '.' & digitsOf(r, r.rand(0 .. 6))
      if r.rand(1) == 0:
        result.add (if r.rand(1) == 0: "e" else: "E")
        if r.rand(1) == 0:
          result.add '-'
        elif r.rand(1) == 0:
          result.add '+'
        result.add '0'.repeat(r.rand(0 .. 3)) & $r.rand(0 .. 30)
    elif shape == 1:
      result.add digitsOf(r, r.rand(16 .. 80))
      if r.rand(1) == 0:
        result.add "e" & $r.rand(-40 .. 40)
    elif shape == 2:
      result.add digitsOf(r, r.rand(1 .. 4)) & '.' & digitsOf(r, r.rand(40 .. 240))
      if r.rand(1) == 0:
        result.add "e" & $r.rand(-80 .. 80)
    else:
      result.add digitsOf(r, r.rand(1 .. 8)) & "e" & $r.rand(-400 .. 400)
    if r.rand(5) == 0:
      result = " ".repeat(r.rand(0 .. 2)) & result & " ".repeat(r.rand(0 .. 2))

  proc converted(text: string): tuple[ok: bool, v: float64] =
    try:
      (true, toNumber(stringCell(text)))
    except ValueError as e:
      doAssert "too large" in e.msg, text & ": " & e.msg
      (false, Inf)

  proc agreeStrtod(text: string) =
    var stop: cstring
    let want = cStrtod(text.cstring, addr stop)
    doAssert stop != nil and (stop[0] == '\0' or stop[0] == ' '),
      "strtod left " & $stop & " of " & text
    let got = converted(text)
    if want == Inf or want == NegInf:
      doAssert not got.ok, text & " accepted " & $got.v
    else:
      doAssert got.ok, text & " refused " & $want
      doAssert bits(got.v) == cast[uint64](want),
        text & " got " & $got.v & " want " & $want

  block againstStrtod:
    # Fails while parseFloat drops digits: a seeded text then disagrees with strtod.
    discard setlocale(0, "C")
    var r = initRand(20261210)
    for _ in 0 ..< 100_000:
      agreeStrtod(randomPlain(r))

  block midpoints:
    # Fails when the conversion rounds a constructed tie the wrong way.
    var r = initRand(7)
    var buf = newString(1200)
    var made = 0
    var k = 0
    while made < 3_000:
      var word = r.next() and 0x7FFF_FFFF_FFFF_FFFF'u64
      if k mod 4 == 0:
        word = word and 0x000F_FFFF_FFFF_FFFF'u64
      if k mod 4 == 1:
        word = word and 0x0000_0000_0000_00FF'u64
      inc k
      let a = cast[float64](word)
      if a == a and a != Inf and nextup(a) != Inf:
        let b = nextup(a)
        midstr(a, b, buf.cstring, 1200)
        let tie = $buf.cstring
        let even = if (cast[uint64](a) and 1) == 0: a else: b
        let got = converted(tie)
        doAssert got.ok, tie & " refused a finite midpoint"
        doAssert bits(got.v) == bits(even), tie & " got " & $got.v
        let e = tie.find('e')
        doAssert e > 1, tie
        var above = tie
        above[e - 1] = '1'
        let up = converted(above)
        doAssert up.ok and bits(up.v) == bits(b), above
        var below = tie
        var last = e - 1
        while below[last] in {'0', '.'}:
          dec last
        below[last] = char(ord(below[last]) - 1)
        for i in last + 1 ..< e:
          if below[i] == '0':
            below[i] = '9'
        let down = converted(below)
        doAssert down.ok and bits(down.v) == bits(a), below
        inc made
