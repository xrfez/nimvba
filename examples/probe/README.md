# Excel probe

This kit answers questions about how your Excel treats a DLL. You run one macro
once, and it writes one table. Copy that table and send it back as text.
Nothing has to be installed or built.

You need 64-bit desktop Excel for Windows. The zip holds three DLL files,
`Probe_Checks.bas` (the macro) and this text.

## Run it

1. Before unpacking, right-click `NimProbe-Excel.zip`, choose Properties, tick
   Unblock (if the box is there) and press OK.
2. Unpack all of it into a new local folder outside OneDrive, for example
   `C:\NimProbe`.
3. In Excel, make a new workbook and save it into that folder as an "Excel
   Macro-Enabled Workbook (*.xlsm)". It has to be saved before the macro runs.
4. Press Alt+F11, then File, Import File, and choose `Probe_Checks.bas`.
5. Return to Excel, press Alt+F8, select `RunProbes` and press Run. If Excel
   shows a bar about macros, choose Enable Content and run it again.

## While it runs

The macro makes its own sheet, `ProbeResults`, in your workbook and writes
three columns: Probe, Result and Detail. Many rows show an error on purpose.
Leave the workbook alone until it finishes.

- The timing rows use about 1 GB of memory and **can take several minutes**.
  Excel may say "Not Responding" and look hung. Wait. To leave out the largest
  timing, change `RunLargeTiming As Boolean = True` to `False` near the top of
  the module before you run it.
- **The last rows may close Excel.** That is itself a result. The workbook is
  saved just before them. If Excel closes, open your `.xlsm` again and copy the
  table from `ProbeResults`. Rows that read `NOT RUN` were not reached.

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

Optional: after the first run, do the same again in a folder inside your
OneDrive. It shows whether the DLL can be found when Excel reports the workbook
as a web address. Send that table too.
