# Excel probe

This kit answers questions about how your Excel treats a DLL. You run one macro
once, and it writes one table. Copy that table and send it back as text.
Nothing has to be installed or built.

You need 64-bit desktop Excel for Windows. The zip holds two DLL files,
`Probe_Checks.bas` (the macro) and this text.

## Run it

1. Before unpacking, right-click `NimProbe-Excel.zip`, choose Properties, tick
   Unblock (if the box is there) and press OK.
2. Unpack all of it into a new local folder outside OneDrive, for example
   `C:\NimProbe`.
3. In Excel, make a new workbook and save it into that folder as an "Excel
   Macro-Enabled Workbook (*.xlsm)". It has to be saved before the macro runs.
4. Press Alt+F11. In the Project window on the left, click VBAProject (your .xlsm) first,
   so the module goes into that workbook and not into PERSONAL.XLSB. Then File, Import File,
   and choose `Probe_Checks.bas`.
5. Do this next, before anything else in the editor: Debug, Compile VBAProject.
   If a Compile error box appears, send its text and the highlighted line, and stop.
6. In the editor: Tools, Options, General, Break on Unhandled Errors. If Break
   on All Errors is selected, the debugger stops at the first deliberate error
   and the table is never finished.
7. If Excel does not offer to enable macros, open File, Options, Trust Center, Macro Settings
   (the button is Trust Center Settings, then Macro Settings). Enable macros, or
   notifications, then return and run again.
8. Return to Excel, press Alt+F8, select `RunProbes` and press Run. If Excel
   shows a bar about macros, choose Enable Content and run it again.

## While it runs

The macro makes its own sheet, `ProbeResults`, in your workbook and writes
three columns: Probe, Result and Detail. Many rows show an error on purpose.
Leave the workbook alone until it finishes.

- The two timing rows (`I byref-result` and `I local-assign`) each build a
  200000 by 96 array of doubles, about 150 MB, and may hold two or three copies
  of it. They can take a minute or more. Excel may say "Not Responding" and
  look hung. Wait. To leave them out, change `RunLargeTiming As Boolean = True`
  to `False` near the top of the module before you run it.
- The last rows may close Excel. Before either call, the workbook is saved with
  `J call-fresh` and `J call-cached` reading "about to call; if this is still
  here, the call ended Excel". If Excel closes, open the `.xlsm` again and copy
  the table. A row that still says that is the call that ended Excel. If both
  still say it, the first of those calls ended Excel. Rows that read `NOT RUN`
  were not reached. A call that returns something other than `pong-next` reads
  `stale or wrong`, and its detail gives the status and the type of the result.

## Send the table

1. On the `ProbeResults` sheet click cell A1 and press Ctrl+A. This selects the
   table, columns A to C.
2. Press Ctrl+C and paste it into your message as plain text.

The table contains folder paths, which usually include your Windows user name.
Change that part before sending if you prefer.

## A second run

Quit Excel completely first: the DLL stays loaded until Excel closes. The last
rows also replace `NimProbe.dll` with another file, so delete the folder and
unpack the zip again.
