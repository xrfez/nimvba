Only `basic` builds a DLL at present; its `.bas` files and the Excel demo in examples/basic/README.md predate the new export shape and do not work with it until the example is replaced.

# Movable Basic example

Use 64-bit desktop Excel for Windows and the x64 `NimBasic.dll`. If you need to
build the DLL, see the [build commands](../../README.md#development).

1. Create a workbook with a worksheet named **Example**. Save it as an Excel
   Macro-Enabled Workbook (`.xlsm`) in a local folder such as `C:\Nim Demo`.
   Place `NimBasic.dll` beside it.
2. Press **Alt+F11** and choose **File > Import File**. Import the generated
   declarations in `Basic.bas` and the `RunExample` macro in `Basic_Movable.bas`.
   Save the workbook.

| Optional label cell | Value cell | Output |
|---|---|---|
| B11 | C11 | **Result (3 + 4)**, the number `7` |
| B12 | C12 | **Loaded DLL**, the full path reported by Windows |
| B13 | C13 | **Status**, `Running...` followed by `DLL call completed.` or an error |

The **Example** sheet needs editable cells C11, C12, and C13. A dialog explains
how to restore the sheet or make the cells editable if needed. Fix that and run
again without quitting Excel. The macro clears C11 and C12 at the start of each
run and leaves the labels in place. On unsupported Excel, a dialog asks you to
open the workbook in 64-bit desktop Excel for Windows.

Each run loads `NimBasic.dll` by absolute path from the workbook's folder, calls
`nimvbaInit`, calls `nimAdd`, then calls `nimvbaDeinit`. A repeat `nimvbaInit`
does nothing and keeps the library's state. Calling cleanup after every run is
safe: it releases COM resources and collects garbage, and the runtime stays up,
so the next run still uses the loaded DLL. Closing the workbook or resetting
VBA does not require quitting Excel.

Quit Excel completely only when the status says `NimBasic.dll` is already loaded
from another folder, or before moving the workbook and the loaded DLL together.

## Accept the demo

Run these in 64-bit desktop Excel. Do not quit Excel between them.

1. **First run.** Press **Alt+F8**, select **RunExample**, and click **Run**.
   C11 is `7`, C12 is the full path of `NimBasic.dll` beside the workbook, and
   C13 is `DLL call completed.`
2. **Run again** while the workbook stays open. C11 is `7`, C12 is the same
   path, and C13 is `DLL call completed.`
3. **Close and reopen** the workbook without quitting Excel, then run
   **RunExample**. C11 is `7`, C12 is the same path, and C13 is
   `DLL call completed.`
4. **Reset VBA.** In the VBA editor, choose **Run > Reset**, then run
   **RunExample**. C11 is `7`, C12 is the same path, and C13 is
   `DLL call completed.`
5. **DLL renamed away.** Rename `NimBasic.dll`, then run **RunExample**. C11 and
   C12 are blank. C13 asks you to place the x64 `NimBasic.dll` next to the
   workbook and shows the expected path. Restore the file name and run again.
   C11 is `7`, C12 is that path, and C13 is `DLL call completed.`

A copy of `NimBasic.dll` already loaded from another folder is the exception:
C11 and C12 are blank, and C13 shows that path and tells you to quit Excel
completely. After you quit, reopen that workbook and run **RunExample**. C12
then shows its own DLL path.
