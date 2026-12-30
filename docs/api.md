# Nim API

Import `nimvba` to work with worksheet values and export procs to VBA.
Run `nim apidoc` to rebuild this page from the declarations and comments in `src/`.

[Back to the documentation](index.md)

### errNull

```nim fragment
errNull = 0x800A07D0'i32
```

`#NULL!`

### errDiv0

```nim fragment
errDiv0 = 0x800A07D7'i32
```

`#DIV/0!`

### errValue

```nim fragment
errValue = 0x800A07DF'i32
```

`#VALUE!`

### errRef

```nim fragment
errRef = 0x800A07E7'i32
```

`#REF!`

### errName

```nim fragment
errName = 0x800A07ED'i32
```

`#NAME?`

### errNum

```nim fragment
errNum = 0x800A07F4'i32
```

`#NUM!`

### errNA

```nim fragment
errNA = 0x800A07FA'i32
```

`#N/A`

### CellKind

```nim fragment
CellKind = enum
  ckEmpty,                  ## Empty worksheet cell.
  ckNumber,                 ## Worksheet number.
  ckBoolean,                ## Worksheet Boolean.
  ckString,                 ## Worksheet text, including the empty string.
  ckError                    ## Worksheet error.
```

The worksheet value stored by a `Cell`.

### Cell

```nim fragment
Cell = object
  case kind*: CellKind       ## Selects the active payload.
  of ckEmpty:
    nil
  of ckNumber:
    number*: float64         ## The numeric value.
  of ckBoolean:
    boolean*: bool           ## The Boolean value.
  of ckString:
    text*: string            ## Owned text, including any embedded NUL bytes.
  of ckError:
    errorCode*: int32 ## The raw signed 32-bit code. Compare with `errNull`, `errDiv0`, `errValue`,
                      ## `errRef`, `errName`, `errNum`, or `errNA`.
```

A worksheet value with ordinary Nim value semantics. Defaults to Empty.

### emptyCell

```nim fragment
func emptyCell(): Cell {.raises: [], tags: [], forbids: [].}
```

Creates an Empty worksheet cell.

### numberCell

```nim fragment
func numberCell(number: float64): Cell {.raises: [], tags: [], forbids: [].}
```

Creates a numeric worksheet cell.

### booleanCell

```nim fragment
func booleanCell(boolean: bool): Cell {.raises: [], tags: [], forbids: [].}
```

Creates a Boolean worksheet cell.

### stringCell

```nim fragment
func stringCell(text: string): Cell {.raises: [], tags: [], forbids: [].}
```

Creates a text cell. All bytes, including embedded NULs, are preserved.

### errorCell

```nim fragment
func errorCell(errorCode: int32): Cell {.raises: [], tags: [], forbids: [].}
```

Creates an error cell with the supplied raw signed 32-bit code.
Use `errNull`, `errDiv0`, `errValue`, `errRef`, `errName`, `errNum`, or `errNA`
for the corresponding worksheet error.

### Equality (`==`)

```nim fragment
func `==`(a, b: Cell): bool {.raises: [], tags: [], forbids: [].}
```

Compares kind and payload. Two Empty cells match. Numbers use float64
equality and text compares byte for byte.

### tryNumber

```nim fragment
func tryNumber(cell: Cell): Option[float64] {.raises: [], tags: [], forbids: [].}
```

Returns the value this cell contributes to worksheet arithmetic, or `none`
where `toNumber` raises `ValueError`.

### toNumber

```nim fragment
proc toNumber(cell: Cell): float64 {.raises: [ValueError], tags: [], forbids: [].}
```

Returns the value this cell contributes to worksheet arithmetic.
A finite number is unchanged, Empty is 0, `true` is 1 and `false` is 0. Text is
a number only when it is a plain decimal number: an optional sign, digits
with an optional decimal point, an optional exponent, and spaces around
it, such as `" -1.5e3 "`. Any other text ("1,000", "$5", "50%",
"1/2/2020", "1_000", "0x10", "inf") and text too large for a cell raise
`ValueError`. A value too small to be a float64 rounds to 0. A number that
is not finite and an error cell also raise `ValueError`.

### vbaExport

```nim fragment
proc twice(x: float64): float64 {.vbaExport.} = x * 2
```

Exports a Nim proc or func for calls from VBA code only.

You can still call it from Nim.
VBA gets a `Function` if the proc returns a value and a `Sub` otherwise.
A worksheet cell that calls the function gets `#VALUE!`, even through another
VBA function. Use `vbaFormula` to allow calls from a cell.

Use these types for parameters and results. In a list or table, `T` can be
any number type in the table, `bool`, `string` or `Cell`.

| Nim | What VBA passes |
| --- | --- |
| `int16` | `Integer` |
| `int32` | `Long` |
| `int64`, `int` | `LongLong` |
| `uint8` | `Byte` |
| `float32` | `Single` |
| `float64`, `float` | `Double` |
| `bool` | `Boolean` |
| `string` | `String` |
| `Cell` | `Variant` holding one value |
| `seq[T]` | `Variant` holding one value, a list, a row or a column |
| `seq[seq[T]]` | `Variant` holding one value, a list as one row, or a table |

A list comes back as a 1-based array and a table as a rectangular 1-based
array with two dimensions. Aliases and `distinct` scalar or element types
use their base type. The compiler rejects unsupported types, generic procs
and duplicate export names, ignoring case. It also rejects a proc or parameter
named like a VBA keyword (`next`) or a cell reference (`tax2`).

A list or table of numbers accepts numbers, dates and currency only. Any other
cell, Empty included, fails the call with error 20003. For a list or table the
message names the row and column, for one value it says `the value`.

Use `var` only on a `Cell`, list or table to replace the caller's `Variant`.
If the proc raises or any replacement fails, all the variables keep their
old values. If you pass the same variable twice, the last write wins.

Parameters with defaults become `Optional` in VBA and must come last. Only
numbers, `bool` and `string` take defaults. Use a literal number, `true`,
`false` or a printable ASCII string. Floating-point defaults must be finite
in the parameter's type.
Integer defaults must be between -2^53 and 2^53 inclusive.

If your proc raises, VBA gets error 20003 with `<proc>: <message>`, even for
a `Defect` such as an index out of bounds. Build the DLL with `-d:release`
to keep the required checks. The compiler rejects `-d:danger`, `--panics:on`,
`-d:nimPanics` and `--exceptions:quirky`. Keep overflow, bounds, range,
object and field checks and assertions on at the exported proc.

An unhandled exception in top-level code or running out of memory ends Office.
Load files and settings inside the proc so VBA can handle a failure.
Check sizes read from cells before allocating memory.

### vbaFormula

```nim fragment
proc twice(x: float64): float64 {.vbaFormula.} = x * 2
```

Makes a Nim proc or func callable from both VBA and an Excel worksheet cell.

Use the parameter types, result types and defaults listed under `vbaExport`.
The same error and DLL rules apply. In a worksheet cell, a failed call shows
`#VALUE!`. A formula must return a value and cannot take `var` parameters.

Beyond the names `vbaExport` refuses, choose a name other than an Excel worksheet
function, `r`, `c`, `rc` or an Excel 4.0 macro name that Excel refuses in formulas,
such as `step`, `run` or `error`. The compiler checks these names without regard to
case.

### vbaMap

```nim fragment
proc twice(x: float64): float64 {.vbaMap.} = x * 2
```

Applies a Nim proc or func to one value, a list or a table from VBA or a worksheet.

Pass a `Variant` such as a range's `Value2`. The result has the same shape.
An array result is a new 1-based array of Variants. The input array is not
copied, so this form suits very big ranges.

With `proc f(c: Cell): Cell`, your proc runs once for each cell, including
empty cells and errors.

With `proc f(x: float64): float64`, it runs once for each cell that counts
as a number under `toNumber`. Finite numbers keep their values. Empty counts
as 0, true as 1 and false as 0. Plain decimal text counts if it converts
to a finite number.

The numeric form passes worksheet errors through unchanged. Other inputs that
cannot be converted give `#VALUE!`. A non-finite result gives `#NUM!`.
These errors affect only that cell. An unreadable value such as `Null` or an
object fails the whole call.

If your proc raises, the whole call fails with VBA error 20003. The message is
`<proc>: the value: <message>` for one value and
`<proc>: row R, column C: <message>` for an array, counting from 1. In a worksheet
cell, a failed call shows `#VALUE!`.

The compiler rejects other signatures, `var` parameters and defaults.
Calling-convention pragmas such as `inline` and `cdecl` are allowed.
Follow the naming rules of `vbaFormula` and the DLL rules of `vbaExport`.
