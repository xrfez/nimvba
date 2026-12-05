# Writing results to a worksheet

Import `WorksheetWriter.bas` as a standard module in the Excel VBA editor.
Pass a scalar or a two-dimensional array in a Variant, along with a destination range.

```vb
Dim result As Variant
ReDim result(-1 To 0, 4 To 4) As Variant
result(-1, 4) = "Total"
result(0, 4) = 42
WriteResult Worksheets("Sheet1").Range("B2"), result
```

The first element goes in the destination range's top-left cell. The array bounds
determine the number of rows and columns, including single-row and single-column
arrays. Excel receives the rectangle in one `Value2` assignment. A scalar goes
in the top-left cell, so scalar `Empty` clears that cell. An unallocated array
has no row bounds and leaves the sheet untouched. A two-dimensional array with
known bounds and zero rows propagates Excel's native
`anchor.Resize(0, columns).Value2 = result` error before any cell changes.
Arrays such as `Array()` and rectangles with rows but zero columns leave the
sheet untouched. Arrays of unsupported rank with a nonempty first dimension
raise `vbObjectError + 513` before any worksheet write.

Excel applies the same rules as a direct VBA `destination.Value2 = result`
assignment into cells with the same formatting. Excel can interpret numeric-looking
text such as `"00123"` as a number and formula-looking text such as `"=1+1"` as a
formula. The workbook author controls destination formatting and can set the
cells to Text before writing when the strings should be treated as text.

To check the writer in 64-bit Windows Excel, also import `Writer_Usage.bas` and run
`VerifyWorksheetWriter`. It compares scalar and rectangular results against
direct `Value2` assignments in General and Text cells, checking the stored value,
its VBA type, the number format, and whether Excel stored a formula. The zero-row
check uses Windows Automation's `SafeArrayCreate` to allocate a rank-two Variant
array with zero row elements and checks both dimensions' bounds. It compares
the writer's `Err.Number` with the native resize error and checks that both sets
of sentinel cells retain their original values. It uses a new workbook and
closes it without saving on success. If a check fails, the workbook stays open
for inspection.
