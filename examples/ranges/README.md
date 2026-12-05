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
in the top-left cell. Empty arrays leave the sheet untouched. Nonempty arrays of
unsupported rank raise `vbObjectError + 513` before any worksheet write.

Excel applies the same rules as a direct VBA `destination.Value2 = result`
assignment into cells with the same formatting. Excel can interpret numeric-looking
text such as `"00123"` as a number and formula-looking text such as `"=1+1"` as a
formula. The workbook author controls destination formatting and can set the
cells to Text before writing when the strings should be treated as text.

To check the writer in Excel, also import `Writer_Usage.bas` and run
`VerifyWorksheetWriter`. It compares scalar and rectangular results against
direct `Value2` assignments in General and Text cells, checking the stored value,
its VBA type, the number format, and whether Excel stored a formula. It uses a
new workbook and closes it without saving on success. If a check fails, the
workbook stays open for inspection.
