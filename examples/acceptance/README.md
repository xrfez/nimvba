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
The last rows, listed below, can end or hang Excel. Before each of them the workbook is
saved and the row reads "about to run". If Excel closes, or shows "Not Responding" for longer
than the row's limit below, end Excel in Task Manager. Then open Acceptance.xlsm again
without running anything, close any recovered "Book" without saving it, and copy
Acceptance.xlsm back. The row that still reads "about to run" is the one that stopped Excel;
the rows after it read "NOT RUN".

@risky-limits@

A second run needs a fresh copy of the folder: row z-swap-first replaces Accept.dll.

The swap rows after z-close replace and free Accept.dll while Excel runs; each can fail
only that row. z-swap is the last of the swap rows; j-xlm runs after it.
z-swap-first: Accept_Unload, AcceptNext.dll copied over Accept.dll, then the first call of
Accept.version(), which must return "next" with no error.
z-swap-cell: the cell c-build wrote =build() into before the swap; after a full
recalculation it must show "next". What it showed before the recalculation is reported.
z-freed: Accept.dll is freed with FreeLibrary until Windows no longer has it loaded,
without Accept_Unload, as another workbook's unload would; the next Accept.version() must
bind again and return "next". The detail says how many frees it took.

What some rows tell
-------------------
A row reads NO VERDICT when Accept could not judge it; its detail holds the error and,
after "; got", what the row produced, cut at 200 characters. An Excel error value is
shown as <Error N>, or <Error> when its number will not convert.

c-greet: a function marked only vbaExport, typed into a cell, shows #VALUE! there; b-greet
calls the same function from the macro and gets its text.

b-words: functions named alias, error, lib, ptrsafe and step, each with a parameter named
by another of the five, called from the macro. `step` is a VBA-only function: Excel refuses
that name in a cell formula.

c-build: =build() typed into a cell shows "first", the build loaded before the swap;
z-swap-cell recalculates the same cell after it.

g-err: Err.Number after a division by zero under On Error Resume Next and then a call of
a library function; a library call is expected to clear Err, so read Err before the next call.

j-time-vba: the seconds 100,000 calls from the macro of a vbaExport function take; each such
call asks Excel whether the caller is a cell.

j-time-formula: the seconds the same count of calls of a vbaFormula function with the same
arguments takes, to compare with j-time-vba.

j-names: which names on the library's list of Excel worksheet functions this Excel does not
know; a function a later Excel adds is not found by this row until the list is updated.

z-cost: monotonic wall-clock nanoseconds per cell inside Accept.dll on a 20,000 x 96
table. The row reports allocation and release of an empty Variant array, text reads and
writes, and maps of numbers, numbers stored as text, and words. The verdict checks that
all seven measurements are present.

z-loop: what a plain VBA loop and the DLL take for the same work on a 20,000 x 96 table of
numbers in a temporary workbook, in wall-clock seconds from VBA's Timer. Two jobs: a simple
one, every number times 3 (MyLib.scaleBy), and a real one, the median of each row
(Accept.rowMedians; VBA copies the row into an array and uses an insertion sort). Each job
is done by a VBA loop over the array that Value2 gives and by one DLL call. Only the
times-3 loop runs down the columns; the median loop goes row by row. Both produce
arrays of Doubles, and their results must be equal. Accept.rowMedians requires at least one
column in a table with rows. Reading the range and writing each result back are timed apart.
The simple job is also done cell by cell, on 2,000 x 96 cells only, because that is slow.
A step shorter than half a second is repeated. The line gives the time of one pass and a
positive whole number of passes.
Screen updating and automatic calculation are off.

j-xlm: the last row, after z-swap. Which of 123 Excel 4.0 macro function names, every one
tried, Excel refuses when `=name()` is written into a cell (refused on write; the detail
gives the error number), which it accepts (accepted and what the cell showed, 20 characters
at most), and how many are free (`#NAME?`), so that a function of that name could be used.
An accepted name already shows as "accepted, cell showed". `step` must be refused on the
write. The row never fails. It also tries a made-up name, which must be free; the detail
says when `step` or that name is not as expected, as the result then proves nothing. The
lists are in the detail, cut at what one cell holds. The row writes only its scratch cell.

If Excel will not open the workbook or shows no modules
-------------------------------------------------------
Make a new workbook in this folder and save it as .xlsm with two sheets.
In the VBA editor (Alt+F11), File, Import File: the six files in modules\
(MyLib.bas, Accept.bas, Gone.bas, Bits.bas, Stale.bas, Acceptance.bas).
Run Debug, Compile VBAProject, then RunAcceptance as in step 4, and copy that workbook back.
