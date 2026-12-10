# Worksheet DLL ABI check

Build from the repository root with Zig on Windows or Linux.

```sh
zig cc -target x86_64-windows-gnu -std=c11 -municode tests/native/worksheet_abi.c -loleaut32 -o worksheet_abi.exe
```

Run from Windows with the path to the built x64 DLL.

```powershell
.\worksheet_abi.exe 'C:\path\to\NimWorksheet.dll'
```

The caller resolves `nimvbaInit`, `nimDoubleWorksheetCells`, and `nimvbaDeinit`.
It calls `nimvbaInit` twice before the checks and, after `nimvbaDeinit`, checks
that scalar calls still work before and after another `nimvbaInit`.
It checks the Windows Automation ABI, scalar values, a mixed rectangle at
non-one-based and Excel one-based coordinates, two-dimensional bounds and cell
coordinates, source/result independence, and the native Excel `#VALUE!` SCODE
for both a scalar `VT_BYREF | VT_R8` input and that unsupported tag in the last
cell of a rectangle. After rejection, the caller checks that the source still
has the expected bounds, cell values, and ByRef target. The caller resolves the
DLL argument to an absolute path before loading. A passing run prints
`Worksheet ABI checks passed.` A failure prints the check and exits nonzero.
This standalone check requires a DLL argument and runs outside the Nim test
runner.
