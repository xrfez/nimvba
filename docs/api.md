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
A finite number is unchanged, Empty is 0 and a Boolean is 1 or 0. Text is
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

Exports an ordinary Nim proc to VBA, for VBA code only: use it for what no worksheet
formula should call, and `vbaFormula` for what one may. The function VBA gets for a
proc with a result refuses a call from a worksheet cell before the DLL is called, with
the error `<name> cannot be used in a cell: it is not marked vbaFormula`, so the cell
shows `#VALUE!`. VBA offers no way to tell a cell from the VBA function a cell calls,
so a call through your own VBA function typed into a cell is refused too. A proc with
no result becomes a Sub, which a cell cannot call. The proc stays as written and callable from Nim; the
macro adds a stub `<name>_<hash8>` with the C signature `int32 __stdcall (<arguments>,
VARIANT *result)` on Windows and adds the export to the compile-time list of
`nimvba/registry` (`vbaExports`). A library build (`nim c --app:lib`, with or without
`-o`) writes the VBA module and the manifest of the list (`nimvba/codegen`) beside the
output file. `nim check` writes nothing; without `-o` it also knows no DLL name, so the
rules on that name wait for the build, and every other name rule still applies. Two
exports whose names differ only in case are refused: VBA could not tell them apart.
Numbers cross by value, `bool` as an `int32` (non-zero is true) and text as a pointer to
a BSTR's UTF-16 data (VBA's `StrPtr`). A list, table or `Cell` crosses as a pointer to the
caller's Variant, read through `nimvba/marshal`'s `read` and never changed, unless the
parameter is `var`: after the proc returns, the new value of every `var` parameter is
built and checked (`prepare`) before the first is swapped in (`commit`), so a raise, a
Defect or a refused replacement (status 2, `<parameter>: <message>`) leaves every
caller variable as it was. When the same VBA variable is passed for two write-back
parameters, the last one written wins. The stub
returns 0 with the value in `result`, 1 when an argument could not be used (invalid
UTF-16 text; a cell of the wrong kind, `<proc>: <parameter>: row R, column C holds ...`;
a shape the parameter cannot take), 2 when the proc raised an ordinary error, or its
result or a write-back could not be delivered (a ragged table, a whole number too large
for a cell, invalid UTF-8 text, a typed VBA array that cannot hold the new value), and
3 when Nim detected a bug
(an overflow, an index out of bounds, a failed assert); on failure `result` holds the
text `<proc>: <message>`. The stub starts the Nim runtime on the first call, so no
start-up call is needed. Built with `--noMain`, a call that the starting thread itself
makes while the library is starting (top-level code that calls back into the DLL) returns
status 3 with the text `<proc>: called while the library is starting`; a second thread
calling meanwhile waits for the start and then runs normally. Built without `--noMain`,
Windows starts the runtime when the DLL is loaded and such a call runs normally.

The rule for a DLL (`--app:lib`): every exception that reaches the stub is reported,
and the build is a compile error at the exported proc when a Defect could not reach
the stub (`--panics:on`, `-d:nimPanics`, `--exceptions:quirky`), or when one of the six
checks `-d:danger` removes (`overflowChecks`, `boundChecks`, `rangeChecks`,
`objChecks`, `fieldChecks`, `assertions`) is off at that proc, however it was turned
off. `-d:release` keeps all six. What the proc calls, and a `{.push.}` inside its
body, are the author's: code compiled with a check off, and what Nim never checks (a
nil dereference, a stack overflow, `quit()`, a `float` out of range converted to an
integer), gives a wrong result or ends the process.

### vbaFormula

```nim fragment
proc twice(x: float64): float64 {.vbaFormula.} = x * 2
```

Exports a proc to VBA as a function a worksheet formula may call, and VBA code too.
It differs from `vbaExport` by not refusing a call from a cell, by refusing a `var`
parameter, by refusing a proc with no result, and by refusing the name of an Excel
worksheet function (case ignored; `nimvba/excelnames`) and the names `r`, `c` and `rc`
in any letter case, which are cell references in Excel, and the Excel 4.0 macro function
names Excel refuses in a cell formula (`step`, `run`, `error`, ...; any letter case).
The proc, its stub and the DLL rules are those of `vbaExport`.

### vbaMap

```nim fragment
proc twice(x: float64): float64 {.vbaMap.} = x * 2
```

Exports a per-cell proc to VBA: `proc f(c: Cell): Cell` or `proc f(x: float64):
float64`. VBA passes one value, a one-dimensional or a two-dimensional array (a Range's
`Value2`, a Variant or a typed array) and gets the same shape back, a fresh 1-based
array of Variants for an array: the proc is called once per cell, with no copy of the
input, so it is the form for very big ranges. The `Cell` form gets each cell as it is.
The `float64` form follows worksheet arithmetic (`Cell`'s `toNumber`): Empty is 0, a
Boolean 1 or 0, text a number only when it is a plain decimal number; an error cell
passes through, a cell that is not a number gives `#VALUE!` and a result that is not
finite `#NUM!` in that cell, not a failed call. A raise inside the proc fails the whole
call (status 2, or 3 for a Defect) with `<proc>: row R, column C: <message>`; a cell
that cannot be read (an object, Null) is status 1. The stub has the shape and the
rules of `vbaExport`'s, and the export is in the same list and generated files. A proc
named as one of Excel's own worksheet functions, or `r`, `c`, `rc` or an Excel 4.0 macro
function name Excel refuses in a cell (case ignored), is a compile
error. Any other signature, `var` included, is a compile error at the proc's line that
shows the two accepted ones.
