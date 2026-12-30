# Getting started

You will have a function written in Nim that you call from VBA and from a worksheet cell.
It runs from a DLL that sits beside your workbook.

## What you need

- 64-bit Excel for Windows. The self-check in [Put it into Excel](#put-it-into-excel) tells whether yours is.
- Nim 2.2 or newer, installed so that the check below prints its line. [Nim's install page](https://nim-lang.org/install.html) says how.
- [Git](https://git-scm.com/). `git --version` prints a line like `git version 2.39.5`.
- On Linux: [Zig](https://ziglang.org/). `zig version` prints its version, like `0.17.1`.

Check Nim first. Make an empty folder and save this in it as `hello.nim`:

```nim
# Nim builds this through a C compiler and runs it.
echo "Nim ", NimVersion, " builds and runs programs for ", hostCPU
```

Open a terminal in that folder (on Windows, Command Prompt) and run `nim c -r hello.nim`.
The last line is `Nim 2.4.4 builds and runs programs for amd64`, with your version. On Windows it must end in `amd64`.
If it is not, see [If it does not work](#if-it-does-not-work) before you go on.

Install nimvba with `nimble install https://github.com/xrfez/nimvba`.
[Install](../../README.md#install) says more, and shows how to use Atlas instead.

## Write the Nim file

Save this beside `hello.nim` as `mytool.nim`:

```nim
import std/[math, strutils]
import nimvba

proc hypotenuse*(a, b: float64): float64 {.vbaFormula.} =
  ## The long side of a right triangle.
  sqrt(a * a + b * b)

proc wordCount*(text: string): int32 {.vbaExport.} =
  ## The number of words, for VBA code.
  int32(text.splitWhitespace.len)
```

`{.vbaFormula.}` marks a function for VBA and worksheet cells.
`{.vbaExport.}` marks one for VBA only.

## Build the DLL

### On Windows

Open Command Prompt in the folder with `mytool.nim` and run the build:

```bat
nim c --app:lib -d:release -o:MyTool.dll mytool.nim
```

### On Linux

Excel needs a 64-bit Windows DLL, so use Zig to target Windows from Linux.
Save this once, beside `mytool.nim`, as `config.nims`.
If the folder has a `config.nims` already, add these lines to it.

```nim
import std/os

when defined(dll) and hostOS != "windows":
  # On Linux, a `--app:lib` build makes a 64-bit Windows DLL with Zig.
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

Nim expects a single compiler program name, so `config.nims` creates a `zigcc` script that runs `zig cc`.
Then run the same line as on Windows:

```sh
nim c --app:lib -d:release -o:MyTool.dll mytool.nim
```

### What you get

The folder now holds `MyTool.dll`, the VBA module `MyTool.bas` and the manifest `MyTool.json`.
A build with Zig also leaves files that Excel does not need.
The name after `-o:` names the DLL and the VBA module.
It has at most 31 characters. A name that VBA or the module already uses is a compile error;
[Names](../architecture.md#names) has the rules for it, exports and parameters.
Nimvba warns when the build targets another OS or produces a `.dll` without `--app:lib`.

## Put it into Excel

1. On Linux, copy `MyTool.dll` and `MyTool.bas` to the Windows computer.
2. Save a workbook as `.xlsm`.
3. Put `MyTool.dll` in the same folder.
4. Choose `Enable Content` if the yellow bar appears.
5. Open the VBA editor (`Alt-F11`).
6. Choose `File → Import File…` and select `MyTool.bas`.
7. Open the Immediate window (`Ctrl-G`).
8. Type `?MyTool_SelfCheck` and press Enter.

`ok, nimvba <version>` means the DLL was loaded and test values arrived in it unchanged.

## Call it

### From VBA

1. Choose `Insert → Module`.
2. Paste this into the new module:

```vba
Sub TryMyTool()
    Debug.Print hypotenuse(3, 4)
    Debug.Print wordCount("from nim to excel")
End Sub
```

3. In Excel, press `Alt-F8`, select `TryMyTool`, and choose `Run`.
   `MyTool_Unload` appears first in the list.

The Immediate window shows `5` and `4`.

### From a cell

1. Type `3` in `A1` and `4` in `B1`.
2. Type `=hypotenuse(A1,B1)` in another cell. It shows `5`.
3. Type `=wordCount("from nim to excel")` in another cell. It shows `#VALUE!`.

`wordCount` is marked `{.vbaExport.}`, so only VBA may call it.
Follow these steps to use it in a cell.

1. Change the pragma on `wordCount` to `{.vbaFormula.}`.
2. Type `MyTool_Unload` in the Immediate window.
3. Build again. On Linux, copy the new `MyTool.dll` and `MyTool.bas` to the Windows computer. Replace the workbook's `MyTool.dll`.
4. In the VBA editor, right-click the old `MyTool` module and choose `Remove MyTool…`. Answer `No` if it asks whether to export the module first.
5. Choose `File → Import File…` and select the new `MyTool.bas`.
6. Enter `=wordCount("from nim to excel")` again. It shows `4`.

## Change the code

To change the code while Excel stays open, type `MyTool_Unload` in the Immediate window.
Build again and replace the workbook's `MyTool.dll`.
If you changed only a function's body, you can call it again right away.
If you added, removed or renamed an export, or changed its signature or pragma,
remove the old `MyTool` module before importing the new `MyTool.bas`.

## If it does not work

- `nim c -r hello.nim` does not print its line: Nim is not ready on this computer, and no later step works until it is. A message with `external compiler program` means the C build failed; the lines before it say why. Follow [Nim's install page](https://nim-lang.org/install.html) until the line appears.
- The line ends in `i386` on Windows: this Nim is 32-bit, and 64-bit Excel cannot load the DLL it builds. Install the 64-bit Nim.
- Excel says `… is not a 64-bit Windows library (Windows error 193).`: Windows did not take the file as a 64-bit DLL. Two builds that make such a file: one by a 32-bit Nim on Windows (the check's line ends in `i386`), and one on Linux in a folder without the `config.nims` of [On Linux](#on-linux). Mend the one that is yours, build again and replace the workbook's `MyTool.dll`.
- `nimble install` says `Unable to identify url`: Nimble did not reach the repository through Git. If `git --version` prints no version, Git is not on `PATH`; if it prints one, this computer did not reach github.com.
- On Linux the build stops with `zig: not found`: Zig is not on `PATH` in that terminal. `zig version` must print its version there.
- `MyTool.dll was not found beside this workbook (…). Copy it into that folder.`: do that.
- `MyTool.dll is a 64-bit library and needs 64-bit Excel for Windows.`: your Office is 32-bit. Install 64-bit Office.
- `Microsoft has blocked macros from running because the source of this file is untrusted.`: close Excel, right-click the file, choose `Properties`, tick `Unblock`. Do the same for the DLL.
  Reopen your trusted workbook and choose `Enable Content` if the yellow bar appears.
  If policy prevents it, ask your administrator.
- `MyTool.bas does not match MyTool.dll (wordCount changed or is missing). Import the MyTool.bas built with this DLL.` Remove the old `MyTool` module, then import the new file.
- `cannot open file: nimvba`: Nim does not find the library. Run the [install line](../../README.md#install). With Atlas, build in the folder where you ran it.

## Where to go next

- [Worksheet cells](worksheet.md) shows how to write formulas over ranges.
- [Passing values](pass-values.md) shows how to pass text, numbers, ranges and dates.
- [Release](release.md): build the DLL to give away, and give the workbook to someone.
- [A larger example](../../examples/mylib/README.md): a whole library with the VBA that calls it.
