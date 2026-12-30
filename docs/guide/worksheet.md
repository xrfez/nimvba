# Worksheet cells

This page starts where [Getting started](getting-started.md) ends. You'll write a
worksheet function that discounts one price and two that return a column of
results, with a choice of how to handle blanks, text and errors.

## Which pragma

| What you want | What you write |
|---|---|
| A function callable from VBA or a worksheet formula, with a result you shape yourself | [`{.vbaFormula.}`](../api.md#vbaformula) |
| A function callable from VBA or a worksheet formula that applies the same operation to each cell and keeps the input shape | [`{.vbaMap.}`](../api.md#vbamap) |
| A proc for VBA calls only, including any proc with no result | [`{.vbaExport.}`](../api.md#vbaexport) |

Use one of these pragmas to export a proc or func. The `*` marker controls Nim
visibility. Both cell pragmas require a result and disallow `var` parameters, so
a formula can return a value without changing its arguments. A `vbaFormula`
export can [take or return a `Cell` directly](../../README.md#lists-tables-and-cells)
and can return a list or table with dimensions it determines as it runs.
It can also produce a result without a source range.

## Discount a column of prices

Save this as `prices.nim`. Each function takes 25% off numeric prices. `discountPrices` applies
worksheet arithmetic, while `reviewPrices` flags anything other than a numeric
price or an existing worksheet error for review.

```nim
import nimvba

proc discountPrice(price: float64): float64 {.vbaFormula.} =
  price * 0.75

proc discountPrices(price: float64): float64 {.vbaMap.} =
  discountPrice(price)

proc reviewPrices(c: Cell): Cell {.vbaMap.} =
  case c.kind
  of ckNumber:
    result = numberCell(discountPrice(c.number))
  of ckError:
    result = c
  else:
    result = errorCell(errNA)
```

`import nimvba` provides the pragmas and the [`Cell` API](../api.md#cell),
including its kinds, constructors, named error codes, equality, `toNumber` and
`tryNumber`. Code that only handles cells can import `nimvba/cell`. Use
`case c.kind` before reading the `number`, `boolean`, `text` or `errorCode`
payload. `ckEmpty` has no payload. Return `c` to preserve its kind and value.
`stringCell("")` makes a text cell distinct from Empty. Text can hold Unicode
and embedded NUL bytes.
Compare a `ckError` cell's `errorCode` with `errNA` to recognize `#N/A`.
The raw code is `0x800A07FA`. VBA makes that error with `CVErr(2042)`.
Read [`toNumber`](../api.md#tonumber) for the rules used by numeric maps.
[`tryNumber`](../api.md#trynumber) offers the same conversion as an `Option[float64]`.
Import `std/options` to inspect it.

Use the build setup from the first guide. On Linux, put its
[`config.nims`](getting-started.md#on-linux) beside `prices.nim`. From the
folder containing `prices.nim`, run the build.

```sh
nim c --app:lib -d:release -o:Prices.dll prices.nim
```

Put `Prices.dll` beside your macro-enabled workbook and import `Prices.bas`.
Enter `?Prices_SelfCheck` in the Immediate window of 64-bit Excel for Windows.
A successful check begins with `ok, nimvba`.

Enter these inputs on a blank worksheet. Leave `A3` empty, type `'40` in `A5`
to store the digits as text, and enter `=1/0` in `A6`.

| Cell | Input | `discountPrices` output | `reviewPrices` output |
|---|---|---|---|
| A2 | 100 | 75 | 75 |
| A3 | Empty | 0 | `#N/A` |
| A4 | pending | `#VALUE!` | `#N/A` |
| A5 | text `40` | 30 | `#N/A` |
| A6 | `#DIV/0!` | `#DIV/0!` | `#DIV/0!` |

Enter `=discountPrice(A2)` in `B2` to get the discount for one price.

| Formula | Output range |
|---|---|
| `=discountPrices(A2:A6)` | `C2:C6` |
| `=reviewPrices(A2:A6)` | `D2:D6` |

With dynamic arrays, enter each formula in the first cell of its output range
to spill the results down that column. In older Excel, select each whole output
range, type its formula, then press Ctrl+Shift+Enter.

When Excel recalculates after a change to an input, each range formula that
depends on it runs again over its whole input. If you fill down individual
formulas with one input each, a change recalculates only the formulas that
depend on that input.

## Fast on big ranges

Use one formula for the whole range to make a single DLL call. A formula filled
into every output cell makes one DLL call per cell. For example, `scaleBy` in
[the larger example](../../examples/mylib/mylib.nim) can take the whole table
`A1:D1000` in one call or take 4,000 separate calls if filled across and down
with a single cell as the argument. `vbaMap` reads the input array without
copying it and calls your Nim proc for each applicable value. From VBA, you can
pass a single value or a list as well as a table such as a range's `Value2`.
See [`vbaMap`](../api.md#vbamap) for its supported signatures, what happens when
a value cannot be read or a callback raises, and how to pass values from VBA.

## If it does not work

- `#VALUE!` after entering a numeric map formula can mean that an input cell
  contains text the map cannot convert to a number. The error stays in that
  output cell. Entering a VBA-only function in a worksheet formula can also
  give `#VALUE!`, including when your own VBA function calls it from that cell.
  The generated wrapper raises the function name followed by
  `cannot be used in a cell: it is not marked vbaFormula` before calling the DLL.
- `#NUM!` after returning or writing a NaN or infinite number to the worksheet
  means Excel cannot represent the value. For a map, only that output cell is
  affected. Numeric maps pass existing worksheet errors through as they are.
- `#NAME?` after entering a formula can mean Excel does not recognize the
  function name. Check its spelling and import the generated module.
- `#SPILL!` after entering a range formula can mean an occupied cell blocks the
  result. Clear the cells in the output range below the formula.
- `Prices.dll is a 64-bit library and needs 64-bit Excel for Windows.`
  Run the workbook in 64-bit Excel for Windows.

For either cell pragma, Excel's own function names (`SUM`, `LOG`, `LEFT`, `MAX`)
are reserved because Excel would call its own function. The compiler checks
Microsoft's December 2026 list, so a later addition is caught once the list is
updated. Excel reads `r`, `c` and `rc` as references. It also refuses 103
[Excel 4.0 macro function names](../../src/nimvba/excelnames.nim) in formulas,
including `step`, `run` and `error`. These restrictions ignore case. A VBA-only
export may use these names, and a parameter may use the references and macro
names.

## Where to go next

- [Type mapping](../../README.md#type-mapping-reference) covers the types that cross between VBA and Nim.
- [Check a DLL without Excel](../../README.md#checking-a-dll-without-excel) shows how to call a compiled function from the command line.
