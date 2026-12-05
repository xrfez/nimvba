# Movable Basic example

Use 64-bit desktop Excel for Windows and the x64 `NimBasic.dll`. If you need to
build the DLL, see the [build commands](../../README.md#development).

1. Create a workbook with a worksheet named **Example**. Save it as an Excel
   Macro-Enabled Workbook (`.xlsm`) in a local folder such as `C:\Nim Demo`.
   Place `NimBasic.dll` beside it.
2. Press **Alt+F11** and choose **File > Import File**. Import the generated
   declarations in `Basic.bas` and the `RunExample` macro in `Basic_Movable.bas`.
   Save the workbook.
3. Press **Alt+F8**, select **RunExample**, and click **Run**. Check the **Example**
   sheet, then run the macro again while the workbook stays open.

| Optional label cell | Value cell | Output |
|---|---|---|
| B11 | C11 | **Result (3 + 4)**, the number `7` |
| B12 | C12 | **Loaded DLL**, the full path reported by Windows |
| B13 | C13 | **Status**, `Running...` followed by `DLL call completed.` or an error |

The **Example** sheet needs editable cells C11, C12, and C13. A dialog explains
how to restore the sheet or make the cells editable if needed. The macro clears
C11 and C12 at the start of each run and leaves the labels in place. On unsupported
Excel, a dialog asks you to open the workbook in 64-bit desktop Excel for Windows.

The macro loads the DLL by absolute path, initializes it on first use, and calls
cleanup after the demo call. It keeps the DLL loaded until Excel exits.
Quit Excel completely before moving the workbook and DLL together or replacing the
DLL. To start a fresh session after closing the workbook or resetting VBA, quit
Excel, then reopen the workbook.

## Check the move and error cases

- **Move.** Quit Excel completely. Move the `.xlsm` and `NimBasic.dll` together to
  another local folder with spaces in its name. Open the moved workbook and run
  **RunExample**. Confirm C11 contains `7`, C12 shows the DLL's new path, and C13
  shows `DLL call completed.`.
- **Missing file.** Save the workbook after a successful run and quit Excel.
  Rename `NimBasic.dll`, reopen the workbook, and run **RunExample**. Confirm
  C11 and C12 are blank and C13 shows the expected DLL path. Quit Excel and
  restore the DLL's name.
- **Already loaded elsewhere.** Copy the pair to another local folder and give
  the copied workbook a different filename. Run **RunExample** in the original,
  then run it in the copy in the same Excel process. C13 in the copy should show
  the original DLL path and ask you to quit Excel. Quit Excel, reopen the copy,
  and run it to confirm that C12 shows its own DLL path.
- **Already loaded at the same path.** Run the macro, close just the workbook,
  and reopen it in the same Excel process. Run the macro again. C11 and C12
  should be blank and C13 should say the DLL is already loaded and ask you to
  quit Excel. Repeat from a fresh Excel process with a VBA reset or a second
  workbook saved beside the same DLL in place of closing and reopening.
- **Worksheet unavailable.** Rename **Example**, then run the macro. Restore
  its name, protect C13, and run again. Each run should show a **Nim Basic**
  dialog asking for the **Example** sheet and editable cells C11:C13. Restore
  editing and run again to check that the results appear.
