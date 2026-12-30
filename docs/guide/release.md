# Build a release and give the workbook to someone

This page starts where [Getting started](getting-started.md) ends.
You will have a DLL built for release, and a colleague with 64-bit Excel for Windows who opens
your workbook and uses it.

## Build it

Run this in the folder with `mytool.nim`:

```sh
nim c --app:lib -d:release -o:MyTool.dll mytool.nim
```

Do not use `-d:danger`, `--panics:on`, `-d:nimPanics` or `--exceptions:quirky`, and do not switch off
the overflow, bounds, range, object or field checks or assertions: the compiler refuses these builds.
`-d:release` already optimizes for speed, and ORC is Nim's memory manager unless you choose another.

### Keep the settings in `config.nims`

Save this as `config.nims` beside `mytool.nim`.
If the folder has the `config.nims` of the first guide, replace it with this one.
It holds that file's settings too.

```nim
import std/os

# `nim c mytool.nim` alone builds the DLL to give away.
# Other files in this folder, like `hello.nim`, build as before.
let release = projectName() == "mytool"

if release:
  switch("app", "lib")
  switch("noMain", "on")
  switch("define", "release")
  switch("out", "MyTool.dll")

if (release or defined(dll)) and hostOS != "windows":
  # On Linux, the DLL is a 64-bit Windows DLL, made with Zig.
  let zigcc = thisDir() & "/zigcc"
  if not fileExists(zigcc):
    writeFile(zigcc, "#!/bin/sh\nexec zig cc \"$@\"\n")
    exec "chmod +x " & quoteShell(zigcc)
  switch("os", "windows")
  switch("cpu", "amd64")
  switch("cc", "clang")
  switch("clang.exe", zigcc)
  switch("clang.linkerexe", zigcc)
  switch("passC", "-target x86_64-windows-gnu")
  switch("passL", "-target x86_64-windows-gnu")
  # Nim has already chosen the Linux libraries to link. A Windows DLL has none of them.
  switch("clang.options.linker", "")
```

Then this line makes `MyTool.dll` and `MyTool.bas`:

```sh
nim c mytool.nim
```

## Before you give it away

1. Import the new `MyTool.bas`, after you remove the old `MyTool` module if there is one.
2. Save the workbook.
3. Close the workbook.
4. Open the workbook again.
5. Choose `Enable Content` in the yellow bar.
6. Type `?MyTool_SelfCheck` in the Immediate window and press Enter.

`ok, nimvba <version>` means the DLL was loaded and test values arrived in it unchanged.

## Give the workbook to someone

Two files travel: the workbook, with the module inside it, and `MyTool.dll`.
Keep them in one folder.
Leave `MyTool.bas` and `MyTool.json` at home.
Select the two files, right-click the selection, and compress them to a ZIP.
The ZIP holds the two files at its top level. Send the ZIP.

Your colleague does this:

1. Right-click the ZIP and choose `Properties`.
2. Tick `Unblock` and choose `OK`.
3. Right-click the ZIP and choose `Extract All`.
4. Type `C:\MyTool` as the folder and choose `Extract`.
5. Open the workbook in `C:\MyTool`.
6. Choose `Enable Content`.

Files from mail and the web carry a mark, and Office blocks the macros of a marked file.
Unblocking the ZIP first keeps the mark off the files that come out of it.

Nothing is installed or registered, and no administrator rights or Nim are needed.
A DLL built with Zig needs only what Windows 10 and later bring.
The workbook works in 64-bit Excel for Windows only.

A policy can forbid macros altogether. Then ask the administrator.
A company can also allow macros and block Windows calls from them (a Defender rule,
["Block Win32 API calls from Office macros"](https://learn.microsoft.com/en-us/defender-endpoint/attack-surface-reduction-rules-reference#block-win32-api-calls-from-office-macros)).
The module loads the DLL by such calls, so then nothing in it works.
Ask the administrator before you promise the workbook.
An antivirus may stop a DLL it does not know. Signing the DLL or making an exception is the
administrator's matter.

## Send a new version

Send both files together: the workbook with the new module, and the new `MyTool.dll`.
Your colleague closes Excel and replaces both.

If only one file is replaced, the module may call a function that the DLL does not have in that form,
as after you renamed a function or changed its signature. Then the workbook says
`MyTool.bas does not match MyTool.dll (… changed or … missing). Import the MyTool.bas built with this DLL.`
Where the DLL has every function the module calls, there is no message, and the workbook runs that DLL's code.

## A workbook in OneDrive or SharePoint

Excel then knows the folder as a web address.
nimvba looks under the local OneDrive folders Windows names for `MyTool.dll`, at the longest end of that address it finds there.
So the folder must be synced to the computer, with the DLL in it.
A copy of both files in a local folder outside OneDrive is the simpler choice: nothing has to be looked up.

## If it does not work

Your colleague reads you the message. Type `?MyTool_SelfCheck` in the Immediate window to see it.
In these messages `…` stands for a path or a number.

- `MyTool.dll was not found beside this workbook (…). Copy it into that folder.`
  Put `MyTool.dll` in the workbook's folder. A workbook opened straight from the ZIP has no DLL beside it: extract first.
- `The macros in this project are disabled.`
  Close the workbook, open it again and choose `Enable Content` before you open the VBA editor.
  Once the editor has been open, the yellow bar is gone.
- A cell shows `#NAME?`. The macros are blocked or disabled.
  Close the workbook, unblock it as below, open it again and choose `Enable Content`.
- `Microsoft has blocked macros from running because the source of this file is untrusted.`
  A workbook with the internet mark first opens in `PROTECTED VIEW`. Choose `Enable Editing` to see the red bar with this message.
  Close Excel, right-click the workbook, choose `Properties`, and tick `Unblock`.
  Unblocking the workbook was enough in our trial. Unblock `MyTool.dll` as well because another computer's rules may differ.
- `MyTool.dll is a 64-bit library and needs 64-bit Excel for Windows.`
  Use a computer with 64-bit Excel for Windows. This Excel is 32-bit.
- `… is not a 64-bit Windows library (Windows error 193).`
  Send the DLL again, from a build for 64-bit Windows. Windows did not take this file as one.
- `… could not be loaded (Windows error …).`
  Ask the administrator. Windows refused to load the file; an antivirus is one possible cause.
- `MyTool.dll cannot be located: save this workbook beside it in a local folder (…).`
  Save the workbook in the folder that holds the DLL. The workbook has no folder on a drive yet.
- `MyTool.dll could not be found for a workbook opened from OneDrive or SharePoint (…). Move the workbook and MyTool.dll to a folder outside OneDrive.`
  Do that. The DLL is in none of the local OneDrive folders at that path.
- `MyTool.dll was found in two OneDrive folders (… and …) for this workbook (…). Move the workbook and MyTool.dll to a folder outside OneDrive.`
  Do that. nimvba does not guess which of the two is meant.
- `MyTool.bas does not match MyTool.dll (… changed or … missing). Import the MyTool.bas built with this DLL.`
  Send both files again. One of them is older than the other.

## Where to go next

- [Getting started](getting-started.md#change-the-code): change the code while Excel stays open.
- [Error numbers](../limits.md#error-numbers)
- [Other Office programs](hosts.md): Word, Access, PowerPoint and Outlook.
