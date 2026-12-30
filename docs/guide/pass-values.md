# Passing values between VBA and Nim

This page starts where [Getting started](getting-started.md) ends. You'll pass
text, numbers, a range and dates to Nim, then use the results in VBA or write
them to the sheet.
The module also has `<Name>_Put anchor, value`, which writes a scalar, a list as one row
or a table to the sheet with `Value2`.

## Pass sales data

Save this as `sales.nim`.

```nim
import nimvba

proc orderLabel(item: string, quantity: int32 = 2): string {.vbaExport.} =
  $quantity & " x " & item

proc sumSales(values: seq[float64]): float64 {.vbaExport.} =
  for value in values:
    result += value

proc stockGrid(): seq[seq[Cell]] {.vbaExport.} =
  @[@[stringCell("Item"), stringCell("Stock")], @[stringCell("Apples"), numberCell(12)]]
```

```sh
nim c --app:lib -d:release -o:Sales.dll sales.nim
```

Put `Sales.dll` beside your workbook and import `Sales.bas` as in
[Getting started](getting-started.md#put-it-into-excel). Paste this into
a separate VBA module and run `TrySales` on a blank sheet.

```vba
Sub TrySales()
    Debug.Print orderLabel("Apples")
    Debug.Print orderLabel("Apples", 3)
    Range("A1").Value2 = 3
    Range("A2").Value2 = 4
    Debug.Print sumSales(Range("A1:A2").Value2)

    Range("C1").Resize(2, 2).Value2 = stockGrid()
    Debug.Print Range("C1").Value2
    Debug.Print Range("D1").Value2
    Debug.Print Range("C2").Value2
    Debug.Print Range("D2").Value2
End Sub
```

The Immediate window prints these lines when you run `TrySales`.

```text
2 x Apples
3 x Apples
7
Item
Stock
Apples
12
```

## Which type for what

Use these types with `{.vbaExport.}` or `{.vbaFormula.}`. A `vbaExport` proc
with no result becomes a VBA `Sub`. An alias crosses as its base type. For
example, `type Num = int32` crosses as `Long`. A `distinct` number, `bool`,
`string` or `Cell` also crosses as its base type, alone or in a list or table.
A `distinct` list or table is refused.

| Nim | What you pass in VBA | What comes back in VBA |
|---|---|---|
| `int16` | `Integer` | `Integer` |
| `int32` (`cint`) | `Long` | `Long` |
| `int64`, `int` | `LongLong` | `LongLong` |
| `uint8` (`byte`) | `Byte` | `Byte` |
| `float32` (`cfloat`) | `Single` | `Single` |
| `float64`, `float` | `Double` | `Double` |
| `bool` | `Boolean` | `Boolean` |
| `string` | `String` | `String` |
| `Cell` | One value or a 1 × 1 array | One worksheet value |
| `seq[T]` | A one-dimensional array, a row, a column or one value | A one-dimensional array, written as one row on a sheet |
| `seq[seq[T]]` | A two-dimensional array, a one-dimensional array as one row, or one value | A two-dimensional array |

- Whole `int64` and `int` results are exact in VBA as `LongLong`. Excel cells use `Double`, which can round whole numbers beyond 2^53.
- A number list or table refuses Empty, text, Booleans and errors and tells you which cell held the value. Dates and currency count as numbers.
- Array results start at 1 in each dimension.

In a list or table, `T` can be any scalar type in the table or `Cell`.
For a list, table or `Cell`, pass a Variant, a typed array such as
`Dim a() As Double`, or a range's `Value2`. Nimvba borrows the value for the
call. Without `var`, both successful and failed calls leave it unchanged.

A proc can build a list, table or `Cell` without taking a range. It can decide
the result's size as it runs. Numeric arrays come back as `Double()`. Other
arrays hold Variants. Zero rows come back as an array with zero rows.

Scalar and array text results preserve embedded NULs. See
[the generated declarations](../architecture.md#the-stub-and-its-status-codes)
for the underlying VBA types and how text and Booleans cross.

## Dates

A date reaches Nim as its serial number, whether you pass `Range.Value2` as a
number or `Range.Value` as a VBA Date. Count days from 1899-12-30 for modern
dates in the 1900 system. Excel's fictitious 1900-02-29 needs special handling
if you work with dates that early. A workbook on the 1904 system stores
serials 1,462 days lower. Add 1,462 when reading its raw `Value2` and subtract
1,462 when writing a raw serial there.

Return a number and format the destination cell as a date, or use `CDate` in
VBA to get a VBA Date. This recipe uses whole days and a workbook on the 1900
system. Save it as `saledates.nim`.

```nim
import std/times
import nimvba

let serialEpoch = dateTime(1899, mDec, 30, zone = utc()).toTime

proc saleDateLabel(serial: float64): string {.vbaExport.} =
  let day = serialEpoch + initDuration(days = int64(serial))
  day.utc.format("yyyy-MM-dd")

proc newYearSerial(): float64 {.vbaExport.} =
  let newYear = dateTime(2025, mJan, 1, zone = utc()).toTime
  (newYear - serialEpoch).inDays.float64
```

```sh
nim c --app:lib -d:release -o:SaleDates.dll saledates.nim
```

Put `SaleDates.dll` beside your workbook and import `SaleDates.bas`.
Paste this into a separate VBA module and run `TrySaleDates` on a blank sheet.

```vba
Sub TrySaleDates()
    Range("A1").Value2 = newYearSerial()
    Range("A1").NumberFormat = "yyyy-mm-dd"
    Debug.Print saleDateLabel(Range("A1").Value2)
    Debug.Print saleDateLabel(Range("A1").Value)
    Debug.Print newYearSerial()
End Sub
```

The Immediate window prints these lines when you run `TrySaleDates`.

```text
2025-01-01
2025-01-01
45658
```

## Optional arguments

Put optional parameters last. Use a number literal that's finite in the
parameter's type, `true`, `false` or a string of printable ASCII characters.
Keep whole number defaults within ±2^53. Breaking these rules causes a
compile error at the proc's line. So does using a constant name, a call or
a default on a list, table, `Cell` or `var` parameter. VBA declares the
parameter `Optional` with the same default. The DLL always receives a value.

## If it does not work

- Run the generated `_SelfCheck` first if the call fails to reach the DLL. For
  the sales example, type `?Sales_SelfCheck` in the Immediate window and press
  Enter. Follow the [setup checks](getting-started.md#if-it-does-not-work) if
  it reports a problem.
- Check the input cell named in the error. A bad input value fails with status 1.
  For example, `sumSales: values: row 2, column 1 holds text, expected a number`.
  Count from the top left of the range you passed. If you passed a single cell's
  value, the error says `the value` in place of the row and column.
- For an array result, check the row or cell named in the error. Rows of different
  lengths, `int64` or `int` array elements that a `Double` cannot hold exactly
  and malformed UTF-8 fail with status 2. For malformed UTF-8 the error ends
  with, for example, `row 2, column 1 holds text that is not valid UTF-8`.
- For a single `string` result, check the text at the byte named in the error.
  Malformed UTF-8 fails with status 2 and, for example,
  `the result is not valid UTF-8 text (byte 2)`. The byte is the 1-based position
  of the first malformed sequence. A single `Cell` result says only
  `text is not valid UTF-8`.
- Change the type if the build stops at one that does not cross. The compile
  error names the parameter or result, its type and the supported types at the
  proc's line. Changing `quantity` to `uint32` in the sales example gives
  `parameter 'quantity' has type uint32` followed by the supported types.
  Types such as `uint32`, `char`, `cstring`, `pointer`, `ptr T`, `WideCString`,
  objects other than `Cell`, tuples, enums, arrays, `openArray`, ranges such
  as `Natural` and sequences nested three levels deep are refused.
- Remove `sink` from a parameter. It is refused on every type.
- Use `var` only on a list, table or `Cell` of a `{.vbaExport.}` proc. The error
  for a `var` number, `bool` or `string` lists these forms.
- Export a separate proc for each concrete type in place of a generic proc.
- Give each exported proc its own name. VBA has no overloads.

## Where to go next

- [Worksheet cells](worksheet.md) covers functions you can call from a cell.
- [Write-back](write-back.md) shows how to update a VBA variable.
- [Check a DLL without Excel](check-dll.md) shows how to call a DLL from the command line.
