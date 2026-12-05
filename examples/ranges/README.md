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

To check the writer in Excel, also import `Writer_Usage.bas` and run
`VerifyWorksheetWriter`. It uses a new workbook and closes it without saving
on success. If a check fails, the workbook stays open for inspection.
