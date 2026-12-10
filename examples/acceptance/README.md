NimAccept: the Excel acceptance run
===================================

This folder holds one workbook, Acceptance.xlsm, with every module already inside, and the
DLLs it calls beside it. It needs 64-bit Excel for Windows. One run takes a few minutes.

1. Copy the whole folder to a local folder, for example C:\NimAccept. If it came as a zip,
   extract all files first: do not open the workbook from inside the zip viewer.
2. If the folder was downloaded or copied from another computer, Windows may block its
   macros. Right-click Acceptance.xlsm, choose Properties, tick Unblock, click OK. (For a
   zip, unblock the zip the same way before extracting it.)
3. Open Acceptance.xlsm. Click Enable Editing if Excel shows it, then Enable Content.
4. Press Alt+F8, choose RunAcceptance, click Run. Do not touch Excel until it finishes.
   The Results sheet fills one row at a time: Row, Result, Detail.
5. When it finishes, press Ctrl+S, close Excel and copy Acceptance.xlsm back.

"about to run"
--------------
The last rows (z-make to z-swap) can end or hang Excel. Before each of them the workbook is
saved and the row reads "about to run". If Excel closes, or shows "Not Responding" for longer
than the row's limit below, end Excel in Task Manager. Then open Acceptance.xlsm again
without running anything, close any recovered "Book" without saving it, and copy
Acceptance.xlsm back. The row that still reads "about to run" is the one that stopped Excel;
the rows after it read "NOT RUN".

    z-make       2 minutes        z-twice      2 minutes
    z-put        5 minutes        z-writeback  2 minutes
    z-read       5 minutes        z-close      2 minutes
    z-return     2 minutes        z-swap       30 seconds

A second run needs a fresh copy of the folder: the last row replaces Accept.dll.

If Excel will not open the workbook or shows no modules
-------------------------------------------------------
Make a new workbook in this folder and save it as .xlsm with two sheets.
In the VBA editor (Alt+F11), File, Import File: the six files in modules\
(MyLib.bas, Accept.bas, Gone.bas, Bits.bas, Stale.bas, Acceptance.bas).
Run Debug, Compile VBAProject, then RunAcceptance as in step 4, and copy that workbook back.
