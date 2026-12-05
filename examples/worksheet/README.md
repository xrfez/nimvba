# Worksheet values from Excel

This example doubles the numbers in a cell or rectangular range read with
`Value2`. The result has the same shape. Text (including numeric-looking text),
Empty, Booleans, and worksheet error codes pass through the Nim callback unchanged.

## Build

From the repository root, use Nim 2.4.2, the locked winim dependency, and a
checkout that includes the `nimvba/worksheet` adapter. Both commands produce
`examples/worksheet/NimWorksheet.dll` for 64-bit Windows Excel and regenerate
`examples/worksheet/Worksheet.bas`.

Build natively on Windows with x64 GCC.

```text
nim c --os:windows --cpu:amd64 -d:dll -o:examples/worksheet/NimWorksheet.dll examples/worksheet/worksheet.nim
```

Cross-compile on Linux with Zig and Bash.

```sh
TEMP="${TMPDIR:-/tmp}" TMP="${TMPDIR:-/tmp}" \
nim c --os:windows --cpu:amd64 -d:dll \
  --cc:clang --clang.exe:tools/zigcc --clang.linkerexe:tools/zigcc \
  --passC:'-include tools/nimmain.h' --passC:'-target x86_64-windows-gnu' \
  --passL:'-target x86_64-windows-gnu' \
  -o:examples/worksheet/NimWorksheet.dll examples/worksheet/worksheet.nim
```

## Use in 64-bit Excel

Save a local macro-enabled workbook (`.xlsm`) and put `NimWorksheet.dll` next
to it. Import `Worksheet.bas` and `Worksheet_Usage.bas` using **File > Import
File** in the VBA editor. Also import `examples/ranges/WorksheetWriter.bas`
to write scalar and rectangular results with `WriteResult`.

Add the following to `ThisWorkbook`. Reopen the workbook with macros enabled
so Excel loads the adjacent DLL by its full path before calling `nimvbaInit`.
Keep the workbook and DLL together when moving or sharing them.

```vb
Option Explicit

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" ( _
    ByVal fileName As LongPtr) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" ( _
    ByVal moduleHandle As LongPtr) As Long

Private worksheetDll As LongPtr

Private Sub Workbook_Open()
    worksheetDll = LoadLibraryW(StrPtr(ThisWorkbook.Path & "\NimWorksheet.dll"))
    If worksheetDll = 0 Then Err.Raise vbObjectError + 1, , "Could not load NimWorksheet.dll."
    NimBridge.nimvbaInit
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    If worksheetDll <> 0 Then
        NimBridge.nimvbaDeinit
        FreeLibrary worksheetDll
        worksheetDll = 0
    End If
End Sub
```

With data in `Sheet1!A1:C2`, run this macro from a standard module. It writes
the doubled scalar to `E4` and the mixed rectangle to `E1:G2`.

```vb
Public Sub TryWorksheetNumbers()
    Dim sheet As Worksheet, values As Variant
    Set sheet = ThisWorkbook.Worksheets("Sheet1")

    values = sheet.Range("A1").Value2
    WriteResult sheet.Range("E4"), DoubleWorksheetNumbers(values)

    values = sheet.Range("A1:C2").Value2
    WriteResult sheet.Range("E1"), DoubleWorksheetNumbers(values)
End Sub
```

For a mixed example, enter `2.5`, text `007`, and `FALSE` in the first row.
Leave `A2` empty, enter `=NA()` in `B2`, and enter `-3.25` in `C2`. Format
`F1` as Text so Excel stores the returned `007` as text. The scalar result is
`5`, and the rectangle contains `5`, text `007`, and `FALSE` in its first
row, followed by Empty, `#N/A`, and `-6.5` in its second row.
