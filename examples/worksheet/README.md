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

Use the worksheet caller supplied with the main kit. It provides
`DoubleWorksheetNumbers(ByRef values As Variant) As Variant`, loads the DLL
beside the workbook, and forwards the supplied Variant to
`NimBridge.nimDoubleWorksheetCells`. Keep the macro-enabled workbook (`.xlsm`)
and `NimWorksheet.dll` together when moving or sharing them. If assembling a
workbook, import the generated `Worksheet.bas` as `NimBridge` and use
`examples/ranges/WorksheetWriter.bas` for `WriteResult`.

The workbook author ensures `nimvbaInit` runs before first use (a repeat call
is harmless and keeps the DLL's state) and
`nimvbaDeinit` runs after the last use of that loaded DLL instance. Authors
whose workbooks share an instance in Excel coordinate initialization and
cleanup across those workbooks.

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

## Verification

Run the callback regression from the repository root. It exercises the same
Nim callback the DLL uses, covering Number, text, Boolean, Empty, and error.

```text
nim c -r examples/worksheet/tworksheet_callback.nim
```

For the DLL regression, use an integrated checkout containing the worksheet
adapter and `tests/native/worksheet_abi.c`. Build the example with the Windows
command above. From the repository root in PowerShell with x64 GCC on `PATH`,
build and run the native check against that DLL.

```powershell
gcc -std=c11 -municode tests/native/worksheet_abi.c -o examples/worksheet/worksheet_abi.exe -loleaut32
.\examples\worksheet\worksheet_abi.exe (Resolve-Path .\examples\worksheet\NimWorksheet.dll).Path
```

The native check calls `nimDoubleWorksheetCells` through the Windows ABI and
checks scalar and rectangular results. In the packaged Excel VM workbook, run
the checks from the main sheet. The workbook handles DLL initialization and
cleanup and puts the check names and results together on that sheet.
