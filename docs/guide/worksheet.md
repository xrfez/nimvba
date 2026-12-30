# Worksheet cells

This page starts where [Getting started](getting-started.md) ends. You'll write a
worksheet function that discounts one price and two that return a column of
results, with a choice of how to handle blanks, text and errors.

## Which pragma

| What you want | What you write |
|---|---|
| A result of your own shape | [`{.vbaFormula.}`](../api.md#vbaformula) |
| The same work on every cell | [`{.vbaMap.}`](../api.md#vbamap) |
| Only for VBA code | [`{.vbaExport.}`](../api.md#vbaexport) |

Use exactly one of these pragmas to export a proc or func to VBA, with or without Nim's `*`.
A proc with no result can only use `vbaExport`.
The other two also refuse `var` parameters, because a formula cannot change its arguments.
A `vbaFormula` function can [take or return a `Cell`, a list or a table](pass-values.md#which-type-for-what),
with a size it decides as it runs and with no source range needed.

## Discount a column of prices

Save this as `prices.nim`. Each function takes 25% off numeric prices. `discountPrices` applies
worksheet arithmetic, while `reviewPrices` flags anything other than a numeric
price or an existing worksheet error for review.

```nim
import nimvba

proc discountPrice(price: float64): float64 {.vbaFormula.} =
  ## The price after 25% off.
  price * 0.75

proc discountPrices(price: float64): float64 {.vbaMap.} =
  ## Each price after 25% off.
  discountPrice(price)

proc reviewPrices(c: Cell): Cell {.vbaMap.} =
  ## Discounts numbers, keeps errors and gives #N/A for anything else.
  case c.kind
  of ckNumber:
    result = numberCell(discountPrice(c.number))
  of ckError:
    result = c
  else:
    result = errorCell(errNA)
```

On Linux, put the first guide's
[`config.nims`](getting-started.md#on-linux) beside `prices.nim`, then run this
line in that folder.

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

## Read a cell by its kind

A [`Cell`](../api.md#cell) holds one worksheet value.
Use `case c.kind` before you read the payload.
The payload is `number`, `boolean`, `text` or `errorCode`.

Return `c` to keep a cell as it is.
Excel shows `0` for an Empty result, in a single cell or in a range.
Return `stringCell("")` for a cell that looks empty.
Return `errorCell(errNA)` to show `#N/A`.
To find `#N/A` in an input, check for `ckError`, then compare `errorCode` with `errNA`.
[`toNumber`](../api.md#tonumber) and [`tryNumber`](../api.md#trynumber) turn a cell into a number by the rules a numeric map uses.

For reference, see the [kinds, including empty text](../api.md#cellkind),
[text with embedded NUL bytes](../api.md#stringcell) and the
[raw error codes](../api.md#errna).
VBA makes `#N/A` with `CVErr(2042)`.
Code that only handles cells can import `nimvba/cell`.
Cell text can hold Unicode.
To inspect the result of `tryNumber`, import `std/options`.

## If it does not work

- `#VALUE!` from a numeric map: look for text in the input cell. The map cannot
  turn it into a number, and the error stays in that output cell.
- `#VALUE!` from a VBA-only function: mark the Nim proc `{.vbaFormula.}`, then follow
  [Change the code](getting-started.md#change-the-code) to rebuild, replace the DLL
  and replace the workbook's VBA module. VBA cannot tell whether a cell called the
  function directly or through another VBA function, so the module refuses both calls.
  The module raises an error with the function name and
  `cannot be used in a cell: it is not marked vbaFormula` before it calls the DLL.
- `#NUM!`: look for a NaN or infinite number that your code returns or writes to
  the cell. Excel cannot show it. In a map only that cell is affected, and a
  numeric map passes existing worksheet errors through.
- `#NAME?`: check the spelling and that you imported `Prices.bas`. Excel does not
  recognize the function name.
- `#SPILL!`: clear the cells in the output range below the formula. An occupied
  cell blocks the result.
- `Prices.dll is a 64-bit library and needs 64-bit Excel for Windows.`
  Open the workbook in 64-bit Excel for Windows. This Excel is 32-bit.

If the compiler refuses the name of a `vbaFormula` or `vbaMap` proc, pick another
name. It refuses these, in any letter case:

- Excel's own function names (`SUM`, `LOG`, `LEFT`, `MAX`), because Excel would
  call its own function. The list is Microsoft's of December 2026, so a later
  addition is caught once the list is updated.
- `r`, `c` and `rc`, which Excel reads as references.
- 103 [Excel 4.0 macro function names](../../src/nimvba/excelnames.nim) that Excel
  refuses in formulas, including `step`, `run` and `error`.

VBA-only exports skip the formula-name checks above. All exports must avoid VBA keywords,
cell references such as `ABC1`, and names the generated module uses, such as `Left` and `Split`.
Parameters may use the references and macro names above if they satisfy the VBA
parameter rules.

## Where to go next

- [Passing values](pass-values.md) covers the types that cross between VBA and Nim.
- [Write-back](write-back.md) shows how to update a VBA variable from a Sub.
- [Check a DLL without Excel](check-dll.md) shows how to call a compiled function from the command line.
