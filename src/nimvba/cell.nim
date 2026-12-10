## Owned worksheet values for mixed Nim callbacks. Construct a `Cell` with the
## helper for its kind and use `case cell.kind` to select its payload. Mixed
## callbacks can return a cell unchanged to preserve its kind and value.
## `toNumber` is the value a cell contributes to worksheet arithmetic.

import std/[parseutils, strutils]

type
  CellKind* = enum ## The worksheet value stored by a `Cell`.
    ckEmpty,       ## Empty worksheet cell.
    ckNumber,      ## Worksheet number.
    ckBoolean,     ## Worksheet Boolean.
    ckString,      ## Worksheet text, including the empty string.
    ckError        ## Worksheet error.

  Cell* = object         ## A worksheet value with ordinary Nim value semantics. Defaults to Empty.
    case kind*: CellKind ## Selects the active payload.
    of ckEmpty:
      discard
    of ckNumber:
      number*: float64   ## The numeric value.
    of ckBoolean:
      boolean*: bool     ## The Boolean value.
    of ckString:
      text*: string      ## Owned text, including any embedded NUL bytes.
    of ckError:
      errorCode*: int32  ## The exact signed 32-bit worksheet error code.

func emptyCell*(): Cell {.raises: [].} =
  ## Creates an Empty worksheet cell.
  Cell(kind: ckEmpty)

func numberCell*(number: float64): Cell {.raises: [].} =
  ## Creates a numeric worksheet cell.
  Cell(kind: ckNumber, number: number)

func booleanCell*(boolean: bool): Cell {.raises: [].} =
  ## Creates a Boolean worksheet cell.
  Cell(kind: ckBoolean, boolean: boolean)

func stringCell*(text: string): Cell {.raises: [].} =
  ## Creates a text cell. All bytes, including embedded NULs, are preserved.
  Cell(kind: ckString, text: text)

func errorCell*(errorCode: int32): Cell {.raises: [].} =
  ## Creates an error cell with the supplied code.
  Cell(kind: ckError, errorCode: errorCode)

func skipDigits(text: string; i: int): int =
  result = i
  while result < text.len and text[result] in Digits:
    inc result

func plainDecimalEnd(text: string; first: int): int =
  ## Returns the end of the plain decimal number that starts at `first`:
  ## an optional sign, digits with an optional decimal point and an optional
  ## exponent. Returns -1 when no such number starts there.
  result = -1
  var i = first
  if i < text.len and text[i] in {'+', '-'}:
    inc i
  let whole = skipDigits(text, i)
  var stop = whole
  if stop < text.len and text[stop] == '.':
    stop = skipDigits(text, stop + 1)
  # At least one digit, before or after the decimal point.
  if whole > i or stop > whole + 1:
    result = stop
    if stop < text.len and text[stop] in {'e', 'E'}:
      var e = stop + 1
      if e < text.len and text[e] in {'+', '-'}:
        inc e
      let digitsEnd = skipDigits(text, e)
      result = if digitsEnd > e: digitsEnd else: -1

proc toNumber*(cell: Cell): float64 =
  ## Returns the value this cell contributes to worksheet arithmetic.
  ## A finite number is unchanged, Empty is 0 and a Boolean is 1 or 0. Text is
  ## a number only when it is a plain decimal number: an optional sign, digits
  ## with an optional decimal point, an optional exponent, and spaces around
  ## it, such as `" -1.5e3 "`. Any other text ("1,000", "$5", "50%",
  ## "1/2/2020", "1_000", "0x10", "inf"), text beyond the float64 range, a
  ## number that is not finite and an error cell raise `ValueError`.
  case cell.kind
  of ckNumber:
    result = cell.number
    if result != result or result == Inf or result == NegInf:
      raise newException(ValueError, "the number is not finite")
  of ckEmpty: result = 0.0
  of ckBoolean:
    result = if cell.boolean: 1.0 else: 0.0
  of ckString:
    let text = cell.text
    var first = 0
    while first < text.len and text[first] == ' ':
      inc first
    var last = text.high
    while last >= first and text[last] == ' ':
      dec last
    if last < first or plainDecimalEnd(text, first) != last + 1:
      raise newException(ValueError, "text is not a number")
    discard parseFloat(text.toOpenArray(first, last), result)
    if result == Inf or result == NegInf:
      raise newException(ValueError, "text is a number too large for a cell")
  of ckError:
    raise newException(ValueError, "worksheet error " & $cell.errorCode)
