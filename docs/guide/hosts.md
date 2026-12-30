# Call your functions from Word, Access, PowerPoint, or Outlook

This page starts where [Getting started](getting-started.md) ends.
You need 64-bit Word, Access, PowerPoint or classic Outlook for Windows, or
[another program with 64-bit VBA](#other-vba-programs).

- Use the same Nim file you would use for Excel.
- Build it once per program with `-d:nimvbaHost=<host>` (the default is `excel`).
- Outside Excel there are no worksheet cells. Exports are ordinary VBA functions or subs.

## What works where

| Program | Define value | DLL folder | Worksheet procs (`{.vbaFormula.}`, `{.vbaMap.}`) | Checked in |
| --- | --- | --- | --- | --- |
| Excel | `excel` | Workbook folder | Callable from cells and VBA | Excel |
| Word | `word` | Folder of the document or template that holds the code | Ordinary VBA functions | Word |
| Access | `access` | Folder of the database that holds the code | Ordinary VBA functions | Access |
| PowerPoint | `powerpoint` | Folder of the active presentation | Ordinary VBA functions | PowerPoint |
| Classic Outlook | `outlook` | Folder of `VbaProject.otm` | Ordinary VBA functions | Outlook |
| Other VBA program | `other` | Folder given to `<Name>_Use` | Ordinary VBA functions | Word |

When Excel, Word, or PowerPoint opens the file from a web address, the generated module looks
for the DLL under the local OneDrive folders.

## Word

Save this as `texttools.nim`.

```nim
import std/strutils
import nimvba

proc countWords*(text: string): int32 {.vbaExport.} =
  ## Counts runs of characters separated by ASCII whitespace.
  int32(text.splitWhitespace.len)
```

On Linux, this build needs that guide's
[`config.nims`](getting-started.md#on-linux) beside `texttools.nim`.
Open a terminal in the folder with `texttools.nim` (on Windows, Command Prompt) and build:

```sh
nim c --app:lib -d:release -d:nimvbaHost=word -o:TextTools.dll texttools.nim
```

The build makes `TextTools.dll`, the VBA module `TextTools.bas` and the manifest
`TextTools.json`.

1. Save the Word document as a macro-enabled `.docm` and copy `TextTools.dll` into its
   folder. If you store the code in a template, put the DLL beside that template.
2. Press Alt+F11 to open the VBA editor. Select the document project and use
   **File → Import File** to import `TextTools.bas`.
3. Press Ctrl+G to open the Immediate window, type `?TextTools_SelfCheck` and press Enter.
   `ok, nimvba <version>` means the DLL was loaded and test values arrived in it unchanged.
4. Choose **Insert → Module** and paste this into the new module.

If a **Security Warning** bar appears for the file you created in Word, Access, or PowerPoint,
click **Enable Content**.

```vba
Sub CountSelection()
    MsgBox TextTools.countWords(Selection.Text)
End Sub
```

Type and select `one two three` in the document. Press Alt+F8 and select `CountSelection`.
Click **Run** to see `3` in the message box.

## The same function in another program

For each program below, substitute its define value for `word` in the build line. Build in a
separate folder or keep each program's output together when you copy it. Import the new
`TextTools.bas` into that program's project and paste the example into a new standard module.

### Access

Put the DLL beside the database that holds the VBA code. Press Alt+F11 to open the VBA editor.
Name the database `WordCounts.accdb`. Access names a new database's VBA
project after its file. A VBA module must have a different name from its project. If the names
match, the VBA editor appends `1` on import, so the qualified calls below use the wrong name.

```vba
Public Function QueryWordCount(ByVal caption As String) As Long
    QueryWordCount = TextTools.countWords(caption)
End Function
```

Paste `SELECT QueryWordCount("one two three") AS Words;` into a query's **SQL View**.
Click **Run** to see `3` in the `Words` column.

### PowerPoint

Put the DLL beside the active presentation. Save it as a macro-enabled `.pptm` and give its
first slide a title. Press Alt+F11 to open the VBA editor.

```vba
Sub CountSlideTitle()
    MsgBox TextTools.countWords(ActivePresentation.Slides(1).Shapes.Title.TextFrame.TextRange.Text)
End Sub
```

With that presentation active, press Alt+F8, select `CountSlideTitle`, and click **Run** to
count the words in the first slide's title.

### Classic Outlook

Put the DLL in `%APPDATA%\Microsoft\Outlook` beside `VbaProject.otm`. Outlook requires this
file to stay in that fixed location and opens the project through its own VBA editor.
You cannot open `VbaProject.otm` by itself; start Outlook to reach the project.

Outlook's default disables unsigned macros without asking. Pressing F5 with the cursor in a
macro under that setting shows “The macros in this project are disabled.” In **File → Options → Trust
Center → Trust Center Settings → Macro Settings**, select **Notifications for all macros**.
Restart Outlook. Press Alt+F11 to open the VBA editor and bring up **Microsoft Outlook Security
Notice**. Click **Enable Macros** (the default button is **Disable Macros**).

```vba
Sub CountSubject()
    MsgBox TextTools.countWords(Application.ActiveInspector.CurrentItem.Subject)
End Sub
```

Open a mail message in its own window. Press Alt+F11, put the cursor in `CountSubject`,
and press F5 to count the words in the subject.

## Other VBA programs

Use `other` for a Windows program with 64-bit VBA that has no named build target.
Before the first export call, call `<Name>_Use "<folder>"` with a local drive or UNC folder.
A single trailing backslash is optional (`C:\libs` and `C:\libs\` select the same folder).
To switch folders once the DLL loads, call `<Name>_Unload` first.
The `other` target is unproven outside Word.

```vba
Sub CountSample()
    TextTools.TextTools_Use "C:\libs"
    MsgBox TextTools.countWords("one two three")
End Sub
```

## If it does not work

Press Ctrl+G to open the Immediate window in the VBA editor.
Enter `?TextTools_SelfCheck()`.

- `ok, nimvba` — the DLL loaded and received the test values.
- `TextTools.dll cannot be located` — use the folder in the table. Save a new document or
  presentation before calling the DLL. For `other`, call `TextTools_Use` first.
- `TextTools.dll was not found` — copy the DLL to the folder named in the message.
- `TextTools.dll was found in two OneDrive folders` — move the Office file and DLL together
  to a local folder outside OneDrive.
- `is too long` — nimvba refuses DLL paths of 260 characters or more. Shorten the folder
  path.
- `A shorter module name may help.` — Outlook has a fixed folder. A redirected or roaming
  `APPDATA` folder may be too long by itself.
- `TextTools.dll is a 64-bit library and needs 64-bit Word for Windows.` — the program is
  32-bit. Install the 64-bit edition. The program's name in the message is the one you
  built for. A module built for `other` says "this program" instead.
- `Restart Outlook.` — Outlook's generated module retries once on error 453. If the second
  call also returns error 453, the module raises error 20001 with this instruction.
- `expected excel, word, access, powerpoint, outlook or other` — use a define value from the
  table when building.

For other VBA error numbers, see [The generated files](../../README.md#the-generated-files).
