# Write-back with `var` parameters

This page starts where [Getting started](getting-started.md) ends. You'll write a
VBA Sub that corrects a range of readings in the same variable and puts them
back on the sheet. A plain function result is simpler when the caller wants
one new value.

Save this as `readings.nim`. The meter recorded readings at half their true
value. The first proc corrects one table. The second corrects two.

```nim
import nimvba

proc correctReadings(values: var seq[seq[float64]]) {.vbaExport.} =
  ## Doubles each reading in the table.
  for row in values.mitems:
    for reading in row.mitems:
      reading *= 2

proc correctBoth(first, second: var seq[seq[float64]]) {.vbaExport.} =
  ## Doubles the readings in both tables.
  correctReadings(first)
  correctReadings(second)
```

On Linux, use the [build setup from the first guide](getting-started.md#on-linux)
in the folder with `readings.nim`. Run this line in that folder.

```sh
nim c --app:lib -d:release -o:Readings.dll readings.nim
```

Put `Readings.dll` beside your workbook and import `Readings.bas`. Enter
`?Readings_SelfCheck` in the Immediate window to see a line beginning with
`ok, nimvba`. In 32-bit Excel for Windows, that check raises
`Readings.dll is a 64-bit library and needs 64-bit Excel for Windows.`

Paste this Sub into a standard module.

```vba
Sub TryReadings()
    Dim values As Variant, other As Variant
    Dim whole() As Integer

    Range("A1").Value2 = 3
    Range("A2").Value2 = 5
    values = Range("A1:A2").Value2
    other = values
    Debug.Print "Before " & values(1, 1) & ", " & values(2, 1)
    correctReadings values
    Range("A1:A2").Value2 = values
    Debug.Print "After " & values(1, 1) & ", " & values(2, 1)

    correctBoth values, other
    Debug.Print "Both " & values(1, 1) & ", " & values(2, 1) & _
        " and " & other(1, 1) & ", " & other(2, 1)

    ReDim whole(1 To 2)
    whole(1) = 7
    whole(2) = 9
    On Error Resume Next
    correctBoth values, whole
    Debug.Print Err.Description
    On Error GoTo 0
    Debug.Print "Still " & values(1, 1) & ", " & values(2, 1) & _
        " and " & whole(1) & ", " & whole(2)
End Sub
```

Run `TryReadings` on a blank worksheet to see these lines in the Immediate
window. The assignment to `Value2` writes `6` and `10` to the sheet. Each
later call works on the variables in the Sub.

```text
Before 3, 5
After 6, 10
Both 12, 20 and 6, 10
correctBoth: second: a typed array cannot hold this value; declare the variable As Variant
Still 12, 20 and 7, 9
```

## What a failed call leaves

A failed call leaves every write-back variable as it was. Here `whole` is an
`Integer()` array. Nim can read its numbers, but the new array is a `Double()`.
The call refuses that replacement and leaves `values` and `whole` as they were.

Use `var` on `seq[T]`, `seq[seq[T]]` or `Cell` with `{.vbaExport.}`. The
generated Sub or Function takes the variable `ByRef As Variant`. The DLL
runs the proc on its own copy. It builds and checks every replacement before
moving any of them into the variables. It frees the old values after the move.
If the proc raises, including a Defect, or a replacement cannot be built or
stored, the call fails. With several `var` parameters, either all change or
none do.

## Which variable to pass

| You pass | What happens | What to write |
|---|---|---|
| A `Variant` variable | It can take any supported replacement type. | Copy `Value2` into the variable, call the proc, then assign the variable back to `Value2`. |
| A dynamic typed array of the same element type | The replacement keeps the array's element type. Number lists and tables come back as `Double()`, all others as `Variant()`. | Use `Dim a() As Double` for a `Double()` replacement. |
| A dynamic typed array of another element type | The call fails, and the array stays as it was. | Use `Dim a As Variant`. |
| A typed scalar such as `Dim x As Double` | The call refuses to replace it. | Use `Dim x As Variant`. |
| A fixed-size array such as `Dim a(1 To 3) As Double` | The call refuses to replace it. | Use `Dim a() As Double` with `ReDim`, or use a `Variant` variable. |
| An array in use by a `For Each` | The call refuses to replace the locked array. | Make the call after the loop. |
| The same variable twice | The last replacement written wins. | Pass two variables if you need both results. |

## If it does not work

Declare the variable `As Variant` if the replacement has a different element
type. A typed array can only hold an array of its own element type.
The message is `a typed array cannot hold this value; declare the variable As Variant`.

Declare a scalar variable `As Variant` so it can take a replacement.
The message for a typed scalar is
`a typed scalar cannot be replaced; declare the variable As Variant`.

Declare the array without bounds and size it with `ReDim`, or use a `Variant`
variable. A fixed-size array cannot be swapped out.
The message is `a fixed-size array cannot be replaced; declare it without bounds or As Variant`.

Make the call after the `For Each` loop, when the array is unlocked.
The message is `the array is in use, for example by a For Each over it; call this after the loop`.

## Where to go next

- [Passing values](pass-values.md) lists the VBA and Nim types you can use.
- [Worksheet cells](worksheet.md) shows how to return a result from a formula.
