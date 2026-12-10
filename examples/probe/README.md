# Excel probe

`NimProbe.dll` is a 64-bit Windows DLL. `Probe_Checks.bas` is a hand-written
VBA module with one entry point, `RunProbes`. This repository has no workbook
builder, so there is no `.xlsm` to open. Build the DLL, save a new
macro-enabled workbook beside it, and import the module.

## Build

From the repository root, with Nim 2.4.2 and the locked winim dependency:

```sh
nim probeDll
```

That cross-compiles `examples/probe/probe.nim` with the repository Zig recipe
and writes `examples/probe/NimProbe.dll`. It sets `TMPDIR` to a writable
folder before the compile. On Linux, `examples/probe/check_probe.sh` builds
the DLL and calls every export under Wine. `python3 examples/probe/check_bas.py`
checks that `Probe_Checks.bas` declares those exports with matching arguments.
Build the DLL before the `.bas` check.

## Steps in 64-bit desktop Excel for Windows

1. Copy `NimProbe.dll` to the folder where the workbook will live.
2. Create a new workbook and save it as a macro-enabled workbook (`.xlsm`) in
   that same folder, next to the DLL. Save before running. If Excel shows the
   workbook path as a web address, also keep the DLL in the local OneDrive
   folder whose last folder name matches that path; the macro checks
   `OneDrive`, `OneDriveCommercial`, and `OneDriveConsumer`.
3. Enable macros. Import `examples/probe/Probe_Checks.bas` (Alt+F11, File,
   Import File). The module name is `ProbeChecks`.
4. Leave `RunLargeTiming` as `True` unless the machine cannot spare several
   hundred megabytes. Set it to `False` to skip the 200000 by 96 timing rows.
5. Select the sheet that should receive the table. Run `RunProbes`.
6. The macro writes columns Probe, Result, and Detail from A1 down. It also
   uses columns H, L, and T on that sheet, and may add a temporary sheet for
   the large `Value2` write. Do not edit those cells while it runs.
7. Before it unloads the DLL it writes `about to unload`, saves the workbook,
   then frees the DLL and calls it again. That last call can end Excel. The
   rows above it are already saved.
8. If Excel is still open, copy A1 through the last used row of column C.
   If Excel closed, reopen the saved workbook and copy that same range.
9. Paste the table back as text. Every Detail cell is meant to stand alone,
   so paste all three columns, including the header.

A row whose probe raised has Result `ERROR <number> <text>`. The run keeps
the rows already written and continues.
