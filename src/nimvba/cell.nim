## Owned worksheet values for mixed Nim callbacks. Construct a `Cell` with the
## helper for its kind and use `case cell.kind` to select its payload. Mixed
## callbacks can return a cell unchanged to preserve its kind and value.
## `toNumber` and `tryNumber` convert a cell for worksheet arithmetic.

import std/[bitops, options, strutils]

const
  errNull* = 0x800A07D0'i32 ## `#NULL!`
  errDiv0* = 0x800A07D7'i32 ## `#DIV/0!`
  errValue* = 0x800A07DF'i32 ## `#VALUE!`
  errRef* = 0x800A07E7'i32 ## `#REF!`
  errName* = 0x800A07ED'i32 ## `#NAME?`
  errNum* = 0x800A07F4'i32 ## `#NUM!`
  errNA* = 0x800A07FA'i32 ## `#N/A`

type
  CellKind* = enum ## The worksheet value stored by a `Cell`.
    ckEmpty ## Empty worksheet cell.
    ckNumber ## Worksheet number.
    ckBoolean ## Worksheet Boolean.
    ckString ## Worksheet text, including the empty string.
    ckError ## Worksheet error.

  Cell* = object
    ## A worksheet value with ordinary Nim value semantics. Defaults to Empty.
    case kind*: CellKind ## Selects the active payload.
    of ckEmpty:
      discard
    of ckNumber:
      number*: float64 ## The numeric value.
    of ckBoolean:
      boolean*: bool ## The Boolean value.
    of ckString:
      text*: string ## Owned text, including any embedded NUL bytes.
    of ckError:
      errorCode*: int32
        ## The raw signed 32-bit code. Compare with `errNull`, `errDiv0`, `errValue`,
        ## `errRef`, `errName`, `errNum`, or `errNA`.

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
  ## Creates an error cell with the supplied raw signed 32-bit code.
  ## Use `errNull`, `errDiv0`, `errValue`, `errRef`, `errName`, `errNum`, or `errNA`
  ## for the corresponding worksheet error.
  Cell(kind: ckError, errorCode: errorCode)

func `==`*(a, b: Cell): bool {.raises: [].} =
  ## Compares kind and payload. Two Empty cells match. Numbers use float64
  ## equality and text compares byte for byte.
  if a.kind != b.kind:
    result = false
  else:
    case a.kind
    of ckEmpty:
      result = true
    of ckNumber:
      result = a.number == b.number
    of ckBoolean:
      result = a.boolean == b.boolean
    of ckString:
      result = a.text == b.text
    of ckError:
      result = a.errorCode == b.errorCode

func skipDigits(text: string, i: int): int =
  result = i
  while result < text.len and text[result] in Digits:
    inc result

func plainDecimalEnd(text: string, first: int): int =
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

# A halfway point between two doubles has at most 768 significant digits.
const Keep = 768

type Canon = object
  neg, sticky: bool
  digits: string # significant digits, no leading zero, at most Keep
  e10: int # value = digits * 10^e10, plus less than one unit when sticky

func canon(text: string, first, last: int): Canon =
  var i = first
  if text[i] in {'+', '-'}:
    result.neg = text[i] == '-'
    inc i
  var afterPoint = false
  while i <= last and text[i] in Digits + {'.'}:
    let ch = text[i]
    if ch == '.':
      afterPoint = true
    elif result.digits.len == 0 and ch == '0':
      if afterPoint:
        dec result.e10
    elif result.digits.len < Keep:
      result.digits.add ch
      if afterPoint:
        dec result.e10
    else:
      if ch != '0':
        result.sticky = true
      if not afterPoint:
        inc result.e10
    inc i
  if i <= last: # the exponent, saturated far beyond any text length
    inc i
    var negExp = false
    if text[i] in {'+', '-'}:
      negExp = text[i] == '-'
      inc i
    var e = 0
    while i <= last:
      if e < 100_000_000_000_000_000:
        e = e * 10 + (ord(text[i]) - ord('0'))
      inc i
    result.e10 += (if negExp: -e else: e)

type Range = enum
  rZero
  rBig
  rIn

func rangeOf(c: Canon): Range =
  if c.digits.len == 0:
    return rZero
  let mag = c.digits.len + c.e10 # 10^(mag-1) <= value < 10^mag
  if mag > 310:
    rBig
  elif mag < -330:
    rZero
  else:
    rIn

func signed(c: Canon, v: float64): float64 =
  if c.neg:
    -v
  else:
    v

type Big = seq[uint32] # little-endian, no leading zero limb

func mulAdd(a: var Big, m, c: uint32) =
  var carry = uint64(c)
  for i in 0 ..< a.len:
    let t = uint64(a[i]) * m + carry
    a[i] = uint32(t and 0xFFFF_FFFF'u64)
    carry = t shr 32
  if carry != 0:
    a.add uint32(carry)

func bitLen(a: Big): int =
  if a.len == 0:
    0
  else:
    a.len * 32 - countLeadingZeroBits(a[^1])

func shiftLeft(a: var Big, n: int) =
  if a.len == 0 or n == 0:
    return
  let words = n div 32
  let bits = n mod 32
  var r = newSeq[uint32](a.len + words + 1)
  for i in 0 ..< a.len:
    let v = uint64(a[i]) shl bits
    r[i + words] = r[i + words] or uint32(v and 0xFFFF_FFFF'u64)
    r[i + words + 1] = uint32(v shr 32)
  if r[^1] == 0:
    r.setLen(r.len - 1)
  a = r

func cmpBig(a, b: Big): int =
  if a.len != b.len:
    return cmp(a.len, b.len)
  for i in countdown(a.high, 0):
    if a[i] != b[i]:
      return (if a[i] < b[i]: -1 else: 1)
  0

func subBig(a: var Big, b: Big) =
  # Needs a >= b.
  var borrow = 0'i64
  for i in 0 ..< a.len:
    var t = int64(a[i]) - borrow - (if i < b.len: int64(b[i]) else: 0)
    if t < 0:
      t += 0x1_0000_0000'i64
      borrow = 1
    else:
      borrow = 0
    a[i] = uint32(t)
  while a.len > 0 and a[^1] == 0:
    a.setLen(a.len - 1)

func exactDouble(digits: string, e10: int, sticky: bool): float64 =
  # The double nearest to digits * 10^e10 (ties to even); Inf when beyond the range.
  var num: Big = @[]
  for ch in digits:
    num.mulAdd(10, uint32(ord(ch) - ord('0')))
  var den: Big = @[1'u32]
  if e10 >= 0:
    for _ in 0 ..< e10:
      num.mulAdd(10, 0)
  else:
    for _ in 0 ..< -e10:
      den.mulAdd(10, 0)
  var e2 = bitLen(num) - bitLen(den)
  if e2 > 0:
    den.shiftLeft(e2)
  elif e2 < 0:
    num.shiftLeft(-e2)
  if cmpBig(num, den) < 0:
    num.shiftLeft(1)
    dec e2
  # den <= num < 2 * den and value = (num / den) * 2^e2
  if e2 > 1023:
    return Inf
  let p =
    if e2 >= -1022:
      53
    else:
      e2 + 1075 # mantissa bits a double keeps at this size
  if p < 0:
    return 0.0
  var q = 0'u64
  for _ in 0 .. p: # p mantissa bits, then the rounding bit
    q = q shl 1
    if cmpBig(num, den) >= 0:
      num.subBig(den)
      q = q or 1
    num.shiftLeft(1)
  var m = q shr 1
  if (q and 1) != 0 and (sticky or num.len != 0 or (m and 1) != 0):
    inc m
  let bits =
    if e2 >= -1022:
      (uint64(e2 + 1022) shl 52) + m
    else:
      m
  result = cast[float64](bits) # a carry out of the mantissa lands in the exponent

const Pow10 = [
  1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15,
  1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22,
]

func decimalValue(c: Canon): float64 =
  case rangeOf(c)
  of rZero:
    0.0
  of rBig:
    Inf
  of rIn:
    if c.digits.len <= 15 and abs(c.e10) <= 22:
      # Both operands are exact doubles, so one multiplication or division rounds once.
      var mantissa = 0'u64
      for ch in c.digits:
        mantissa = mantissa * 10 + uint64(ord(ch) - ord('0'))
      let whole = float64(mantissa)
      if c.e10 < 0:
        whole / Pow10[-c.e10]
      else:
        whole * Pow10[c.e10]
    else:
      exactDouble(c.digits, c.e10, c.sticky)

func shortDecimal(text: string, first, last: int, number: var float64): bool =
  # The syntax is already checked. Up to 15 significant digits and 22 places
  # keep both operands exact, so the division rounds only once.
  let sign = text[first]
  var start = first
  if sign in {'+', '-'}:
    inc start
  var whole = 0'u64
  var digits, places = 0
  var afterPoint = false
  for i in start .. last:
    case text[i]
    of '.':
      afterPoint = true
    of Digits:
      whole = whole * 10 + uint64(ord(text[i]) - ord('0'))
      digits += int(whole != 0)
      places += int(afterPoint)
      if digits > 15 or places > Pow10.high:
        return false
    else:
      return false # exponent
  let magnitude = float64(whole) / Pow10[places]
  number =
    if sign == '-':
      -magnitude
    else:
      magnitude
  result = true

type NumberFault = enum
  nfNone
  nfNotFinite
  nfNotNumber
  nfTooLarge
  nfErrorCell

func coerceNumber(cell: Cell, number: var float64): NumberFault {.raises: [].} =
  result = nfNone
  case cell.kind
  of ckNumber:
    number = cell.number
    if number != number or number == Inf or number == NegInf:
      result = nfNotFinite
  of ckEmpty:
    number = 0.0
  of ckBoolean:
    number = if cell.boolean: 1.0 else: 0.0
  of ckString:
    var first = 0
    while first < cell.text.len and cell.text[first] == ' ':
      inc first
    var last = cell.text.high
    while last >= first and cell.text[last] == ' ':
      dec last
    if last < first or plainDecimalEnd(cell.text, first) != last + 1:
      result = nfNotNumber
    elif not shortDecimal(cell.text, first, last, number):
      let c = canon(cell.text, first, last)
      number = signed(c, decimalValue(c))
      if number == Inf or number == NegInf:
        result = nfTooLarge
  of ckError:
    result = nfErrorCell

func tryNumber*(cell: Cell): Option[float64] {.raises: [].} =
  ## Returns the value this cell contributes to worksheet arithmetic, or `none`
  ## where `toNumber` raises `ValueError`.
  var number = 0.0
  if coerceNumber(cell, number) == nfNone:
    result = some(number)
  else:
    result = none(float64)

proc toNumber*(cell: Cell): float64 =
  ## Returns the value this cell contributes to worksheet arithmetic.
  ## A finite number is unchanged, Empty is 0, `true` is 1 and `false` is 0. Text is
  ## a number only when it is a plain decimal number: an optional sign, digits
  ## with an optional decimal point, an optional exponent, and spaces around
  ## it, such as `" -1.5e3 "`. Any other text ("1,000", "$5", "50%",
  ## "1/2/2020", "1_000", "0x10", "inf") and text too large for a cell raise
  ## `ValueError`. A value too small to be a float64 rounds to 0. A number that
  ## is not finite and an error cell also raise `ValueError`.
  case coerceNumber(cell, result)
  of nfNone:
    discard
  of nfNotFinite:
    raise newException(ValueError, "the number is not finite")
  of nfNotNumber:
    raise newException(ValueError, "text is not a number")
  of nfTooLarge:
    raise newException(ValueError, "text is a number too large for a cell")
  of nfErrorCell:
    raise newException(ValueError, "worksheet error " & $cell.errorCode)
