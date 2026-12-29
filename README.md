# nimvba

> **Write idiomatic Nim. Call it from Excel.**

New here or looking for something? [docs/index.md](docs/index.md) lists where to read about each goal.

nimvba is a Nim library that eliminates the boilerplate of building Windows DLLs
callable from VBA/Excel.  One pragma on an ordinary Nim proc — `{.vbaExport.}` (VBA),
`{.vbaFormula.}` (VBA and worksheet cells) or `{.vbaMap.}` (once per cell) — checks its
signature and adds a stub with one calling convention for every export, and building the
DLL writes a ready-to-import VBA module (`.bas`) and a JSON manifest.

```
Excel  ←────────────────────────────────────────────────────────→  Nim DLL
Cells  →  VBA reads range  →  calls DLL function  →  Nim crunches  →  result
```

Excel is slow for heavy computation.  VBA is faster but still interpreted.
Nim compiles to native machine code and is called directly from VBA via a
standard Windows `Declare PtrSafe` interface — **no COM, no add-in SDK needed**.

**Scope:** Excel is the default for the generated module, 64-bit desktop Excel on Windows
([Other Office programs](#other-office-programs), [Limitations](#limitations)).

---

## Why nimvba?

- **One pragma, an ordinary proc** — it leaves your proc as written (callable and
  testable from Nim) and adds an exported stub beside it.
- **A closed list of types, checked at compile time** — numbers, `bool` and `string`;
  anything else is a compile error at the proc's line that says what is supported.
- **Failures are values, not crashes** — every stub returns a status; when your proc
  raises, or overflows or indexes out of bounds, VBA gets the status and the message
  text, and the next call works.
- **No start-up call** — the first call into the DLL starts the Nim runtime.
- **Stale modules cannot bind** — each stub's symbol carries a hash of its resolved
  signature, so a module generated for an older signature names a symbol the DLL no
  longer has, and says which function.
- **A module you import, not `Declare`s you write** — building the DLL writes `MyLib.bas`
  with an ordinary VBA function per export: it loads the DLL beside the workbook and
  raises every failure as a VBA error.
- **`func` and `proc` both supported** — the macro accepts either keyword.

---

## Install

nimvba is not on the Nim package list: install it from its repository address. The machine
needs:

- Nim 2.2 or newer (`nimvba.nimble` records the requirement). The contributor image uses
  Nim 2.4.4, the version nimvba is tested with.
- A C compiler that targets 64-bit Windows. On Windows this is the compiler of your Nim
  installation, such as MinGW-w64 GCC. On Linux nimvba cross-builds with
  [Zig](https://ziglang.org/): `zig` must be on `PATH`. macOS is untested.
- Git, which Nimble and Atlas use to fetch the repository.

For a ready-made environment in Docker or VS Code, with these installed, see
[`contrib/devcontainer/`](contrib/devcontainer/README.md).

With Nimble, from any folder:

```sh
nimble install https://github.com/xrfez/nimvba
```

Or with Atlas, in your project's folder, which needs a `.nimble` file (an empty
`mytool.nimble` will do):

```sh
atlas init
atlas use https://github.com/xrfez/nimvba
```

Either one also fetches [winim](https://github.com/khchen/winim). Nimble installs for every
project on the machine; Atlas keeps the sources in `deps/` and writes their paths into the
folder's `nim.cfg`. After either, `import nimvba` works with no extra build option.

---

## Quick Start

From an empty folder to a function called in Excel, after [Install](#install).

### 1 — Your Nim file

Save this as `mytool.nim`:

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

`{.vbaFormula.}` marks a function for VBA and worksheet cells, `{.vbaExport.}` one for VBA
only.

### 2 — Build the DLL

On Windows:

```bat
nim c --app:lib -d:release -o:MyTool.dll mytool.nim
```

On Linux the same DLL is cross-built with Zig. Nim takes a C compiler as one program name and
Zig's is the two words `zig cc`, so write a two-line script once:

```sh
printf '#!/bin/sh\nexec zig cc "$@"\n' > zigcc
chmod +x zigcc
```

Then build:

```sh
nim c --app:lib -d:release --os:windows --cpu:amd64 \
  --cc:clang --clang.exe:"$PWD/zigcc" --clang.linkerexe:"$PWD/zigcc" \
  --passC:"-target x86_64-windows-gnu" --passL:"-target x86_64-windows-gnu" \
  -o:MyTool.dll mytool.nim
```

Either build leaves `MyTool.dll`, the VBA module `MyTool.bas` and the manifest `MyTool.json`
in the folder (a build with Zig also leaves files that Excel does not need). The name after
`-o:` names the DLL and the VBA module.

### 3 — Import into Excel

1. Save the workbook as `.xlsm` and put `MyTool.dll` in the same folder.
2. Open the VBA IDE (`Alt-F11`), `File → Import File…` and select `MyTool.bas`.
3. Type `?MyTool_SelfCheck` in the Immediate window (`Ctrl-G`). `ok, nimvba <version>` means
   the DLL was loaded and test values arrived in it unchanged.

### 4 — Call it

From VBA, add a module (`Insert → Module`) with this and run `TryMyTool` (`Alt-F8`):

```vba
Sub TryMyTool()
    Debug.Print hypotenuse(3, 4)
    Debug.Print wordCount("from nim to excel")
End Sub
```

The Immediate window shows `5` and `4`.

From a cell, type `=hypotenuse(A1,B1)`. `wordCount` is marked `{.vbaExport.}`, so
`=wordCount(A1)` shows `#VALUE!`.

To change the code while Excel stays open: type `MyTool_Unload` in the Immediate window,
build again, replace the workbook's `MyTool.dll` and call again; the call works. Import
the new `MyTool.bas` when an export was added, renamed or given another signature.

---

## The example, from a clone

[`examples/mylib/`](examples/mylib/) is a larger library, with the VBA that calls it, in this
repository. These steps build it and run it.

### The DLL source

[`examples/mylib/mylib.nim`](examples/mylib/mylib.nim) holds ordinary Nim procs, each marked
`{.vbaFormula.}`, `{.vbaExport.}` or `{.vbaMap.}`. Two of them:

```nim
import nimvba

proc addInts*(a, b: int32): int32 {.vbaFormula.} =
  ## Adds two whole numbers.
  a + b

proc greet*(name: string): string {.vbaExport.} =
  ## Text in, text out.
  if name.len == 0: raise newException(ValueError, "name is empty")
  "hello, " & name
```

### Compile

From the repository root. In a fresh clone, run `nim depsSync` once first (it needs Git and fetches winim into `deps/`).
The `nim c` line is for building on Windows:

```bat
nim c --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim
```

On Linux the same DLL is cross-built with `nim winRelease` (Zig and Bash; see
[Development](#development)):

```sh
nim winRelease
```

Either command writes a Windows DLL to `bin/MyLib.dll`, and `bin/MyLib.bas` and
`bin/MyLib.json` beside it (see [The generated files](#the-generated-files)).

### Import the example

1. Open the VBA IDE (`Alt-F11`).
2. `File → Import File…` → select `bin/MyLib.bas` and `examples/mylib/MyLib_Usage.bas`. To
   replace one, remove the module, then import again.
3. Copy `bin/MyLib.dll` into the **same folder** as your workbook.
4. Save the workbook, then type `?MyLib_SelfCheck` in the Immediate window (`Ctrl-G`).

`ok, nimvba <version>` is the good answer, as above. Otherwise the answer is one line naming the first value that
differs, for example `element 2: expected LongLong 5000000000, arrived Double 5000000000.0`.
A VBA error instead means that the DLL could not be loaded or called.

### Run the demo

Run `Demo` (`Alt-F8`) on an empty sheet. It works on the active sheet and overwrites
`A1:D10`, `F1:I10` and `K1:L2`; it writes its own sample numbers first.

```vba
Sub Demo()
    ' Works on the active sheet and overwrites A1:D10, F1:I10 and K1:L2.
    Dim v As Variant
    Range("A1:D10").Value2 = Evaluate("ROW(1:10)+COLUMN(A:D)")
    Debug.Print addInts(3, 4)
    Range("F1:I10").Value2 = scaleBy(Range("A1:D10").Value2, 3)
    MyLib_Put Range("K1"), summarize(Range("A1:D10").Value2)
    Debug.Print greet("J" & ChrW(246) & "rg")
    v = Range("A1:D10").Value2: normalizeRows v: Range("A1:D10").Value2 = v
    On Error Resume Next
    Debug.Print greet("")
    Debug.Print "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
End Sub
```

In the sheet:

- `A1:D10`: the sample numbers (row number plus column number), then rewritten by
  `normalizeRows` so that each row sums to 1.
- `F1:I10`: the sample numbers times 3, from 6 in `F1` to 42 in `I10`.
- `K1:L2`: `numbers` 40 and `rows` 10.

In the Immediate window, line by line (the last line is the error `greet` raises for an empty
name, shown as text):

```
7
hello, Jörg
Error 20003: greet: name is empty
```

No start-up call is needed. In a cell, `=addInts(A1,B1)` works; `greet` is for VBA only.

---

## Worksheet cells

### Which pragma

| Pragma | Use it for | In VBA | In a cell |
|---|---|---|---|
| `{.vbaFormula.}` | a function a formula may call | yes | yes |
| `{.vbaExport.}` | what only VBA code should call, and every proc with no result | yes | no: `#VALUE!` |
| `{.vbaMap.}` | a per-cell function ([below](#per-cell-functions-vbamap)) | yes | yes |

A `{.vbaExport.}` function typed into a cell raises `<name> cannot be used in a cell: it is
not marked vbaFormula` before the DLL is called. VBA offers no way to tell a cell from the VBA
function a cell calls, so a call through your own VBA function in a cell is refused too.

A formula cannot change its arguments and must return a value, so `{.vbaFormula.}` on a proc
with a `var` parameter or with no result is a compile error.

A `{.vbaFormula.}` or `{.vbaMap.}` proc may not take the name of one of Excel's own worksheet
functions (`SUM`, `LOG`, `LEFT`, `MAX`, ..., case ignored): in a cell Excel would use its own.
The list is Microsoft's as read in December 2026, so a function a later Excel adds is refused
only once the list is updated. A `{.vbaExport.}` proc may use such a name.

Nor may a `{.vbaFormula.}` or `{.vbaMap.}` proc be named `r`, `c` or `rc` in any letter case: the
name is a cell reference in Excel. A parameter, or a `{.vbaExport.}` proc, may carry these names.
Nor may such a proc take the name of an Excel 4.0 macro function that Excel refuses in a cell
formula, in any letter case: `step`, `run` and `error` are three of 103 such names, listed in
`src/nimvba/excelnames.nim`. A parameter, or a `{.vbaExport.}` proc, may carry such a name.

The pragma alone decides: `proc` or `func`, and the `*` marker, play no part, and a proc with
none of the three pragmas is not exported.

A NaN or infinite number returned to a cell, or written to one, shows `#NUM!`.

### One formula over a range

`scaleBy` from [the example](examples/mylib/mylib.nim) takes a table and returns one, so one
formula covers a whole range and the result spills (Excel 365):

| | In the sheet | Calls into the DLL |
|---|---|---|
| One formula | `=scaleBy(A1:D1000,3)` in `F1` | one, for all 4,000 cells |
| Per cell | `=scaleBy(A1,3)` in `F1`, filled across and down | one for each of the 4,000 cells |

Use one formula over the range for large blocks: it is the fast pattern. Use a formula per
cell when each cell stands alone and a change to one input should recalculate only the cells
that depend on it. A [`{.vbaMap.}`](#per-cell-functions-vbamap) function takes a whole range
in one formula too, and Nim sees one cell at a time.

### Mixed worksheet cells in Nim

`import nimvba` brings `vbaExport`, `vbaFormula`, `vbaMap` and `Cell` with its kinds, constructors and
`toNumber`, and nothing else. `Cell` comes from `nimvba/cell`, which a pure Nim callback can
import alone. Build values with
`emptyCell()`, `numberCell(1.25)`, `booleanCell(true)`, `stringCell("text")`,
or `errorCell(2042)`. Use `case cell.kind` to select the corresponding field
(`number`, `boolean`, `text`, or `errorCode`). `ckEmpty` has no payload.

`Cell` owns its text, including Unicode and embedded NUL bytes. `stringCell("")`
is a string cell distinct from Empty, and `errorCell` stores the supplied 32-bit
code exactly. A mixed callback can return a cell unchanged to preserve its kind
and value. `toNumber` is what that cell contributes to worksheet arithmetic:
a finite number unchanged, Empty as 0, a Boolean as 1 or 0, and text only when it
is a plain decimal number: an optional sign, digits with an optional decimal point,
an optional exponent, and spaces around it (`" -1.5e3 "`). Any other text ("1,000",
"$5", "50%", "1/2/2020", "1_000", "0x10", "inf") and text too large for a cell
raise `ValueError`. A value too small to be a float64 rounds to 0. A number that
is not finite and an error cell also raise `ValueError`.
See the [mixed callback test](tests/tcell.nim) for an example.

An export takes and returns `Cell` directly (see [Lists, tables and
cells](#lists-tables-and-cells)), and `{.vbaMap.}` calls a `Cell` proc once per cell (see
[Per-cell functions](#per-cell-functions-vbamap)).

---

## ⚠ Gotchas

### 1 · Text crosses as `StrPtr`, never `As String`

VBA converts a `String` argument of a `Declare` to the ANSI code page before the
call. A `string` parameter therefore arrives as a pointer to the VBA string's own UTF-16
data; the generated function passes `StrPtr(s)` for you. Its length comes from the
string's length prefix, so embedded NUL characters are kept; a null pointer (`StrPtr` of
an unassigned string) is `""`. A text result comes back as a String inside the result
Variant.

### 2 · `bool` arguments are `Long`

A `bool` parameter is declared `ByVal ... As Long`: zero is false and any other value,
including VBA's `True` (-1), is true. A `bool` result is a VBA `Boolean` in the result
Variant.

---

## Type Mapping Reference

A `{.vbaExport.}` or `{.vbaFormula.}` proc takes and returns only these types (or, for
`vbaExport`, returns nothing). An alias or a `distinct` type of one of them crosses as its
base: `type Num = int32` is a `Long`.
A parameter or the result may also be a `Cell` (one worksheet value), a list `seq[T]` or a
table `seq[seq[T]]` whose element `T` is one of these types or `Cell`; see
[Lists, tables and cells](#lists-tables-and-cells).

| Nim type | VBA type | In the declaration | In the result Variant |
|---|---|---|---|
| `int16` | `Integer` | `ByVal As Integer` | `Integer` (`VT_I2`) |
| `int32` (`cint`) | `Long` | `ByVal As Long` | `Long` (`VT_I4`) |
| `int64`, `int` | `LongLong` | `ByVal As LongLong` | `LongLong` (`VT_I8`) |
| `uint8` (`byte`) | `Byte` | `ByVal As Byte` | `Byte` (`VT_UI1`) |
| `float32` (`cfloat`) | `Single` | `ByVal As Single` | `Single` (`VT_R4`) |
| `float64`, `float` | `Double` | `ByVal As Double` | `Double` (`VT_R8`) |
| `bool` | `Boolean` | `ByVal As Long` (non-zero is true) | `Boolean` (`VT_BOOL`) |
| `string` | `String` | `ByVal As LongPtr` (`StrPtr`) | `String` (`VT_BSTR`) |

An `int64` or `int` result is exact in VBA (`LongLong`); in a cell Excel shows it as a Double,
rounded beyond 2^53.

If an exported proc returns a `string` with malformed UTF-8, the call fails (status 2) and
the error gives the 1-based byte position of the first malformed sequence. Scalar and array
text results preserve embedded NULs.

Any other type is a compile error at the proc's line that names the parameter (or
"result"), its type and this list: for example `uint32`, `char`, `cstring`, `pointer`,
`ptr T`, `WideCString`, objects, tuples, enums, arrays, `openArray`, ranges such as
`Natural`, `sink` parameters, a `seq` of three levels and generic procs. `var` on a scalar
or text parameter is refused with what `var` supports.

### Lists, tables and cells

A `seq[T]`, `seq[seq[T]]` or `Cell` parameter is declared `ByRef As Variant`: the caller
passes a Variant, a typed array such as `Dim a() As Double`, or a Range's `Value2`. The DLL
borrows it for the call and never changes it, whether the call succeeds or not. A list takes
a one-dimensional array, one row, one column or one value; a table takes a two-dimensional
array, a one-dimensional array as one row, or one value; a `Cell` takes one value or a 1 x 1
array. A number element is strict: Empty, text, a Boolean or an error cell is refused; dates
and currency count as numbers. A value that cannot be read fails the call (status 1) with
`<proc>: <parameter>: row R, column C holds <kind>, expected <what>`, for example
`sumTable: values: row 2, column 3 holds text, expected a number`.

A list, table or `Cell` result needs no input of its shape: the proc builds it as it goes
and its size is whatever it returns. A list comes back as a one-dimensional 1-based
array (one row), a table as a two-dimensional one; numbers as a `Double()` array,
everything else as an array of Variants; zero rows as an array of zero rows. A table whose
rows differ in length, an `int64` or `int` a double cannot hold exactly (beyond 2^53) and
text that is not valid UTF-8 fail the call (status 2) with a message naming the row, or
the row and column.

### Write-back: `var` parameters

`var` on a `seq[T]`, `seq[seq[T]]` or `Cell` parameter makes the call change the caller's
Variant variable: the generated `Sub` or `Function` passes it `ByRef`. The DLL reads
the variable, runs the proc on its own copy, builds the new value and only then frees the
old one and moves the new one in. When the proc raises (a Defect included) or the new value
cannot be built or stored, the call fails and the variable is exactly as it was. A proc may
have several `var` parameters: every new value is built and checked before the first
variable changes, so either all change or none. When the same VBA variable is passed for
two write-back parameters, the last one written wins. A typed array (`Dim a() As Double`)
takes a new value only of its own element type; otherwise the error says to declare the
variable `As Variant`. A fixed-size array (`Dim a(1 To 3)`) cannot be replaced.

### Default values

A literal default on a number, `bool` or `string` parameter (`factor = 2.0`, `name = "x"`,
`flag = true`) makes the parameter `Optional` in VBA, with the same value; the DLL always
receives a value. A default on a list, table, `Cell` or `var` parameter, a default that is
not a literal (a constant's name, a call), a whole number beyond 2^53, a number that is not
finite, text that is not printable ASCII, and a parameter without a default after one with
a default are compile errors at the proc's line.

### Per-cell functions: `{.vbaMap.}`

```nim
proc twice*(c: Cell): Cell {.vbaMap.} =
  if c.kind == ckNumber: numberCell(c.number * 2) else: c
```

A `{.vbaMap.}` proc is `(c: Cell): Cell` or `(x: float64): float64`; any other signature,
`var` included, is a compile error showing these two. VBA passes one value, a row or a table
(a Range's `Value2` too) and gets the same shape back: the proc is called once per cell and
the input is not copied, so it is the form for very big ranges. The `float64` form follows
worksheet arithmetic, as `=A1*2` does: Empty is 0, a Boolean 1 or 0, text a number only
when it is a plain decimal number; an error cell passes through unchanged, a cell that is
not a number becomes `#VALUE!` and a result that is not finite `#NUM!`, in that cell only.
A raise inside the proc fails the whole call with `<proc>: row R, column C: <message>`.

---

## Initialisation Pattern

Nothing to call: every `{.vbaExport.}` stub starts the Nim runtime on the first call into
the DLL, once. A DLL built with `--noMain` has no `DllMain`, so that first call is what
starts it. Built without `--noMain`, the `DllMain` Nim emits starts the runtime when
Windows loads the DLL, and the stubs do not start it again. Two first calls at the same
time do not both start it: one waits for the other. Built with `--noMain`, a call that the
starting thread itself makes while the library is starting (top-level code that calls back into the DLL) returns status 3 with the text
`<proc>: called while the library is starting`; a second thread calling meanwhile waits for
the start and then runs normally. Built without `--noMain`, Windows starts the runtime when
the DLL is loaded and such a call runs normally. Calls come from Excel's
main thread, which makes every VBA call
into the DLL. A call from another thread is not supported beyond not corrupting that
start.

---

## Building for Release

```bat
nim c ^
  --app:lib ^
  --mm:orc ^
  -d:release ^
  --opt:speed ^
  -o:MyLib.dll ^
  mylib.nim
```

### config.nims shortcut

```nim
when defined(dll):
  switch("app", "lib")
  switch("noMain", "")
  switch("mm", "orc")
  switch("define", "release")
```

Then: `nim c -d:dll -o:MyLib.dll mylib.nim`

---

## Other Office programs

Use `-d:nimvbaHost=<host>` to generate one VBA module per build (Excel by default)
and build the library twice to use it in two programs.

| Program | Define value | Where the DLL must be | Worksheet procs (`{.vbaFormula.}`, `{.vbaMap.}`) | Checked in |
| --- | --- | --- | --- | --- |
| Excel | `excel` | Folder of the workbook | Callable from Excel cells and VBA | Checked in Excel |
| Word | `word` | Folder of the Word document or template | Ordinary VBA functions | Checked in Word |
| Access | `access` | Folder of the Access database that holds the code | Ordinary VBA functions | Checked in Access |
| PowerPoint | `powerpoint` | Folder of the active presentation | Ordinary VBA functions | Checked in PowerPoint |
| Classic Outlook | `outlook` | Folder of Outlook's `VbaProject.otm` | Ordinary VBA functions | Checked in Outlook |
| Other VBA program | `other` | Folder given to `<Name>_Use` | Ordinary VBA functions | unproven outside Word |

When Excel, Word or PowerPoint opens a file from a web address, the generated module looks
for the DLL under the local OneDrive folders.

Enable macros in classic Outlook. Outlook's default disables unsigned macros without
asking: Run in the VBA editor says "The macros in this project are disabled." Set File >
Options > Trust Center > Trust Center Settings > Macro Settings > "Notifications for all
macros", then restart Outlook. When you open the VBA editor (Alt+F11), "Microsoft
Outlook Security Notice" appears; choose Enable Macros (the default is Disable Macros).
Outlook uses a fixed location for `VbaProject.otm`, which you cannot move or
open separately. If the DLL path is 260 characters or more, the error says a shorter
module name may help and a redirected or roaming `APPDATA` folder may be too long by
itself. A second error 453 is raised as error 20001, whose text says "Restart Outlook."

With `other`, call `<Name>_Use "<folder>"` with a local or UNC folder before calling
any exports. One trailing backslash is optional, so `C:\libs` and `C:\libs\` select
the same folder. To switch folders after the DLL loads, call `<Name>_Unload` first.

A VBA module cannot have the same name as its project. Access names a new database's VBA
project after its file, so give the database a different name from the module. If the names
match, the VBA editor adds `1` to the imported module's name.

---

## Examples

[`examples/mylib/`](examples/mylib/) has one proc of each form: scalars, a table of numbers, a
table of cells with a result of another shape, text, write-back and a per-cell function. It
holds [`mylib.nim`](examples/mylib/mylib.nim), the VBA that calls it
([`MyLib_Usage.bas`](examples/mylib/MyLib_Usage.bas)) and a
[README](examples/mylib/README.md) with the build command and what each line shows. The build
writes `MyLib.dll`, `MyLib.bas` and `MyLib.json` into `bin/`; none of them is kept in the
repository.

---

## Checking a DLL without Excel

`tools/nimvbacheck.nim` is a 64-bit Windows console program that checks a built DLL
against its manifest `<Name>.json`. Build it on Windows with
`nim c -o:bin/nimvbacheck.exe tools/nimvbacheck.nim`, or on Linux with `nim winCheck`
(Zig) and run it with Wine.

The tool needs Windows 8 or later (or Wine) and must be allowed to put its child in a job;
where it cannot, every command answers with one JSON object saying so,
`{"ok":false,"errors":[{"message":"nimvbacheck could not start its child process: error 5,
Access is denied."}]}` (with the number and text Windows gives), and exit 2.
Error 1359 is tried at most three times in all, with 400 ms between tries (800 ms in all), because
Wine's CreateProcessW returns that while the previous tool process's job is still being
torn down; any other error is reported at once, in that same object.

```sh
nimvbacheck MyLib.dll [--manifest FILE] [--timeout SECONDS]
nimvbacheck MyLib.dll [--manifest FILE] call greet '["Jörg"]'
nimvbacheck MyLib.dll [--manifest FILE] call greet @args.json
nimvbacheck MyLib.dll [--manifest FILE] --bas MyLib.bas [--usage Mine.bas]
```

Every command runs in a child process of the tool, so the process that reports never
loads the DLL. The child is in a job that ends when the parent dies, by any means, so
a killed parent does not leave the child or its temporary files. Every process the DLL
starts during a command ends when the tool exits. It prints exactly one
JSON object on standard output, whatever the DLL does, and exits with 0 when all is good,
1 when a check failed, a call returned a status
or the DLL crashed or was stopped, and 2 for a usage error or a file that cannot be read.
A child that ends without its object (a crash anywhere, `quit`, `TerminateProcess`)
prints `{"status":"crash","error":"the DLL ended the process before a result: exit code
1"}` (an exception code in hex, such as `0xC0000005 (access violation)`); one that ends
with a code above 2 after its object adds that object as `finished`. A command that takes
longer than `--timeout SECONDS` (default 60) is stopped: `{"status":"crash","error":"no
result within 60 s: the command was stopped"}`. Text the DLL printed (an `echo`, Nim's
`SIGSEGV` message) never reaches standard output: the object holds its first 2,000 bytes
as `output`, with `?` for each byte that is not part of valid UTF-8 (RFC 3629). Windows is asked not to show an error dialog for a crashing child.
Each entry of `errors` has a `message` that names the file and what was expected, the
`file`, and the `export` and `line` when they apply.

`nimvbacheck MyLib.dll` reads the DLL's PE headers first: a 32-bit, non-PE or non-DLL
file is reported in words, before any load. Loading the DLL runs its start code, so
check only a DLL you trust. It then reads `MyLib.json` beside the DLL
(or the `--manifest` file). The required manifest `host` is `excel`, `word`, `access`,
`powerpoint`, `outlook` or `other`. It loads the DLL and reports each export `ok` or `missing`
when `GetProcAddress` does not find its `symbol`. A forwarded symbol is `ok`: a VBA
`Declare` follows it the same way. Each report also gives the manifest's `cell`, whether a
worksheet cell may use the export. Every export entry of a manifest must have the boolean
`cell`; nimvbacheck treats a manifest without it as malformed, exactly as it treats a
non-boolean.

`call <export> '<JSON array>'` (or `call <export> @<file>`, a file holding that
array) calls the export's stub in the DLL through
`DispCallFunc`, without a per-DLL host, and prints `{"status":0,"result":"héllo, Jörg"}`
or `{"status":2,"error":"greet: name is empty"}`. Bytes that are not valid UTF-8 (RFC 3629),
in the file or on the command line, are refused before the call, exit 2, and the message
names the byte offset. Non-ASCII on the command line needs
a UTF-8 locale under Wine (`LANG=C` mangles it before the tool sees it); otherwise pass
the array as `@<file>`. A long array belongs in `@<file>` too: the command line is
short. The arguments are converted by the
parameters' VBA types in the manifest: numbers (whole numbers in range for `Integer`,
`Long`, `LongLong`, `Byte`), `true`/`false`, text as UTF-16 with a BSTR length prefix
(`null` passes VBA's `vbNullString`). A `Variant` parameter takes `null` (Empty), a
number, text, `true`/`false`, `{"error":2015}`, a JSON array as a 1-D Variant array
starting at 0, or an array of equally long arrays as a 2-D one starting at (1, 1). A
missing trailing argument takes the parameter's `default`: the VBA literal the generator
writes (`""` for none, `2`, `0.5`, `True` or `False`, `"text"` with doubled quotes),
converted by that parameter's type. `""` means the argument is required and is refused
before the DLL is loaded. A `default` that is not that text, or a wrong argument count
or kind, is refused before the DLL is loaded. A lone surrogate escape is refused:
`"\ud800"` as not JSON (exit 2), `"\udc00"` as not valid UTF-8 (exit 1); the escaped text
`"\\ud800"` is six ordinary characters. A Nim exception in the tool is one JSON object and
exit 2. The result Variant becomes JSON: numbers,
text as UTF-8, Booleans, arrays nested by rows, Empty as `null`, an error value as
`{"error":2015}`; a write-back parameter's new value is printed under `writeBack`.
A status-0 result whose Variant type is not the one the manifest's `result` names
(Empty for `"result": null`, any type for a Variant) is an error naming both types,
exit 1. Every Variant and string the tool made is freed.

`--bas MyLib.bas` also checks the generated VBA module: it is ASCII, has CRLF line
ends and lines under 1,024 characters, its generated header matches the label for the
manifest's host (`, for Word`, `, for Access`, `, for PowerPoint`, `, for Outlook`
or `, for this program` for `other` after the DLL name, with no suffix for Excel and a
required header for every host), its `Attribute VB_Name` is the DLL's base name,
every `Alias` of a `Declare` from the DLL is a symbol of the DLL and of the manifest (a
stale alias is reported with its line and export), and every manifest export has a
`Declare`. An alias starting `nimvba_` is the library's own support symbol: it must be
in the DLL, need not be in the manifest, and its `Declare` is not checked further. Each
other `Declare` is checked against the manifest: parameter count, order,
`ByVal`/`ByRef` and type, the trailing `ByRef ... As Variant` that takes the result
(under any name) and `As Long`. Text is passed as `ByVal ... As
LongPtr`, a Boolean as `As Long` and a Variant by `ByRef`. Each `Public` wrapper, line continuations joined with single spaces,
is compared with `vbaSignature`, and its result type with `result` when that field is
present. A function with `"cell": false` must first refuse a call from a worksheet cell,
and no other procedure may refuse one.

`--usage Mine.bas` (with `--bas`) checks a hand-written module that calls the generated
one: every call to a procedure the generated module declares `Public` passes an argument
count its signature allows (`Optional` parameters counted). A `name:=` argument is matched
by name: an unknown name, a name given twice, a required parameter left out, and a
positional argument after a named one are each reported with the line. A call inside
`Dim` or `ReDim` bounds is checked too. So is every `MyLib.<name>` call, and every bare
call that looks like the library's (`MyLib_...` or an export of the manifest) but is not
declared, reported with its line. An export may share its name with a word of VBA's syntax
(`error`, `step`, `lib`, `alias`, `ptrsafe`): `On Error`, the `Step` of a `For ... To` line
and the words of a `Declare` are not calls. A statement `Error` with one argument
(`Error 5`) is taken for VBA's own `Error` statement and its count is not checked; write
`Call error(5)` or `MyLib.error 5` to have it checked. The scan is not a VBA parser:
it handles line continuations, comments, string literals, `:`-separated statements,
single-line `If ... Then ... Else` and names hidden by a parameter or variable, but it
cannot see calls inside `With` blocks (`.name`), late-bound calls (`Application.Run`,
`CallByName`, calls through an object variable), `<Other>.<name>` for another module
name, or which `#If` branch applies. A line label that has the name of an export, and
a jump to it, is read as a call of that export with no arguments; give the label
another name.

The manifest is a JSON object with a required `host` and an `exports` array. Per export: `name`, `symbol`,
`form` (`function`, `sub` or `map`), `cell` (a Boolean: whether a worksheet cell may use
it), `doc`, `params` (each `name`, `nim`, `vba`,
`writeBack`, `default`), `result` and `vbaSignature`. `name`, `symbol`, `form`, `cell` and
each parameter's `name`, `nim` and `vba` are required. A missing `cell` is the same error
as one that is not true or false. `writeBack: true` is for a Variant
parameter only; on any other type the manifest is refused.

---

## Development

From a fresh checkout, use Nim 2.4.4 and Git. Sync the dependency checkout to
the commit in `atlas.lock`, then verify the compiler paths.

```sh
nim depsSync
nim depsCheck
```

`nim depsCheck` compares the whole `nim.cfg` and recorded Nimble manifest with the
lock and checks that the configured compiler paths exist. Direct and transitive
requirements, including those of selected dependency features, must account for
the lock entries. Explicit 40-digit hexadecimal commit pins must match the lock.
URL requirements, including `gh:` and `gl:` aliases, must match the locked
repository and owner. The check skips line and block comments and reads
requirement lists across blank and comment lines. Use `nim depsStatus` to compare
the locked and checked-out revisions.

Run `nim test` or `nim asan` from any directory in the checkout on Linux or
Windows. Both build and run the test runner from the checkout root. To select
tests, pass their names. Nim opens the first test argument as a project file
relative to the folder you start from, so a path that does not lead to a file
there may be refused by Nim before the task runs; giving the test's name always
works. Later test arguments match by basename without the extension, regardless
of their folders.

```sh
nim test
nim test tcodegen
nim -d:release test tcodegen
nim test all --compile-only
nim test all --no-display
nim test tcodegen --compile-only
nim asan ttypes
nimble test
```

If a leading separator reaches `nim test` or `nim asan`, the refusal suggests
the test names (or `all`), followed by the runner options.

Put compiler options such as `-d:release` and `--cc:clang` before `test`. Nim
also accepts task spellings such as `Test`. Runner options follow the test
names; without a name, write them after the word `all`, as in `nim test all
--compile-only`. `nim test all` alone is `nim test`, and `nim asan` takes `all`
the same way. `all` is reserved: both tasks stop when `tests/all.nim`,
`tests/tall.nim` or either name under `tests/windows` exists. `nimble test` runs
the whole suite and takes no arguments; give test names and options to `nim
test`. The runner carries the build mode and compiler through to each test,
except `## Under Wine`, which always uses Zig. `nim asan` applies the caller's
`--flags` and then the task's required Clang AddressSanitizer flags.
For nested builds, the runner sets `NIM_TEST_FLAGS` for each compiler and test
process with the C compiler or Wine cross-build flags, build mode, caller's
`--flags` and required flags, in that order. The runner replaces any inherited
value with one shell-quoted command line. It uses `quoteShellCommand` with
POSIX quoting on Linux and Windows quoting on Windows.
Both tasks build the runner with a private executable and compiler cache.
Each invocation has private build and log directories.
Every test compile and run, including
retries, gets a fresh temporary directory that the runner removes at the end and
when it dies from an unhandled exception. On Linux, when the runner or its
process group receives SIGTERM, SIGINT or SIGHUP (Ctrl-C and `timeout` signal
the group), it kills every running compile and test, removes these directories
and exits with status 128 + the signal. If only the outer `nim test` or
`nim asan` process exits, the Linux runner detects the loss at startup or on
its next wait tick and performs the same cleanup with status 143 (SIGTERM).
There is no watch while the runner itself is being built, or during the
blocking `winFlags` read. An earlier signal to the runner keeps its status. An ignored signal, such as
SIGINT while Nim waits for its shell, leaves Nim running. A directly started
runner has no such watch. On Linux, even if SIGKILL ends the runner, its step
wrappers die with it and kill their process groups: the compilers and native
tests, and under xvfb-run also Xvfb. If the group kill fails, the wrapper exits
immediately with status 1. If the wrapper or its child cannot set its
parent-death signal, the runner reports a failed step with the reason in its
log. A process that leaves its group with its own `setsid` can survive, and the
run's build and temporary directories can remain. On Windows a stop does none
of this.

The runner discovers `tests/t*.nim` and `tests/windows/t*.nim`; a test name must
be unique across both. A file whose first comment lines include `## Under Wine` is
Windows-only. On Windows it is compiled and run natively. On Linux the runner
cross-compiles it as an x64 Windows program with the Zig flags `nim winRelease`
uses (`nim winFlags` prints them) before the build-mode flags and `--flags`,
and runs it with Wine, without a display, in a private prefix that each invocation
creates once and removes, after stopping its Wine server, at the end, on a stop
as described above, and when the runner dies from an unhandled exception.
On Linux, the runner starts a detached cleanup helper before Wine setup. If
SIGKILL ends the runner, the helper stops that run's Wine server and processes,
then removes its private prefix and Wine `TMPDIR`. It keeps
the logs and the build directory, and records cleanup errors in `winecleanup.log`. If the helper cannot
start or does not become ready, every Wine test fails with that reason and the other tests still
run. If the helper cannot open `winecleanup.log`, that failure is an early exit
on the readiness pipe, not a missing log. The prefix is
`nim/nimvba-tests/run-*/tmp/wineprefix` under `$XDG_CACHE_HOME`, or under the
temporary directory when that is unset. This needs `zig`, `wine` and `wineserver` on
`PATH` (`--compile-only` needs only `zig`). Without them the test is reported as
`SKIP` with the missing tool, counted as skipped in the summary, and the exit
status does not change. `nim asan` skips these tests.

The Python test files need Python 3.10 or newer.

Use `--compile-only` to build the selected tests without running them. Omit the
names to build every test eligible on the platform and under the requested filters.
Use quotes inside `--flags` to keep spaces in a compiler argument. For example,
`nim test tcodegen --flags:'--path:"dir with space"'` passes one path argument.
The runner exits with status 2 before compiling tests if `--jobs` or `--timeout`
is outside its whole-number range (at least 1 and 0, respectively), or if
`--flags` contains an unterminated quote or a compiler run switch (`-r`, `--r`,
`--run`, or a single-dash word whose letters before `:` or `=` include `r`;
case is ignored). `--timeout:0` turns the limit off.
On Linux, while less than 6 GB of memory is available, the runner starts a compile
or a test only when none of its own is running, whatever `--jobs` says.
`NIM_DEV_MIN_GB` sets that number of GB; a value that is not a whole number of 0
or more is refused with status 2.
When the runner retries a failed test, it saves the first failure as
`<name>.fail.log` and writes the retry to `<name>.log`. It exits with status 1 for
failures, including tests that pass on retry. A test stopped by the runner's
`--timeout` is reported as timed out. A program that returns status 124 is
reported as `exit 124`. When a run passes its time limit, the runner prints
`LIMIT  run <name> passed its limit of <seconds>s; stopping it` at once; with `CI`
or `GITHUB_ACTIONS` set, it also prints `START  compile <name>` and
`START  run <name>` as each step starts. Compiles have no time limit. On Windows
the runner stops a test with `taskkill /T /F /PID <pid>` and keeps its output in
`kill-<pid>.log` beside the logs. After 5 seconds the runner tries to end the
wrapper alone with `TerminateProcess` (elsewhere SIGKILL). On Linux this also
ends its direct child, but further descendants can survive. A wrapper still
running 5 seconds later is reported as
`timed out after <seconds>s and could not be stopped`, and the runner goes on
without it. A directory the runner cannot remove at the end, because a process
left running on Windows keeps a file in it, is named in a line and left.

The tests cover:

- `ttypes`: Nim-to-VBA type mapping.
- `texports`: the `{.vbaExport.}` macro and its list of exports.
- `tcodegen`: the generated VBA module and manifest against golden files, the name rules,
  and the files a library build writes.
- `tcell`: standalone worksheet cell values.
- `tpublic`: what `import nimvba` shows an author, and what it keeps to the library.
- `tdeps`: the dependency checker.
- `tutf8`: the UTF-8 replacement in reported `output`, and the byte offset of text that is not RFC 3629.
- `tretry`: retrying a child start only on error 1359, at most three times.
- `tformat`: the formatting of Nim files.
- `ttester`: the test runner.
- `ttesterwine`: the runner's `## Under Wine` tests, and the runner built for Windows under Wine.
  Its nested builds reuse the caller's Zig global cache, and a missed start reports the
  startup stage and available log tails.
- `trunnercli`: the `nim test`, `nim asan` and `nimble test` tasks.
  Its nested runners use a private `XDG_CACHE_HOME` cleaned up with the test's temporary directory.
- `trefuse`: the compile-time refusals of export types.
- `tabi`, `tforms`, `tmylib` (`tests/windows/`): the stubs of built DLLs, called under Wine
  on Linux; `tmylib` builds the example.
- `tmarshal_read`, `tmarshal_write` (`tests/windows/`): reading and writing worksheet values.
- `tmarshal_fail` (`tests/windows/`): each Windows call of the reading and writing failing in
  turn, built with the fault seam `-d:nimvbaFaults`.
- `tcheck` (`tests/windows/`): `nimvbacheck` against a test DLL and hand-written
  manifest and modules (`fixtures/check/`), run under Wine on Linux. Verifies that killing one
  checker removes its child and temporary files while a concurrent checker still reports JSON.
- `treadme` (`tests/windows/`): builds this README's [Quick Start](#quick-start) from its own
  code blocks and calls the DLL.

Testing the DLL from Excel requires Windows.

```sh
nim fmt   # Format the library, tests, tools, and examples with nph 0.7.0 on Linux
nim docs  # Empty htmldocs/ beside config.nims, then build the API reference there
```

`nim docs` empties that folder first. If it is a link or a placeholder, not a plain folder, or
exists and is not a folder, the task stops with one line naming it and deletes nothing.

On Windows, build the example with
`nim c --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim`, or
`nimble example_mylib`. With Zig and Bash on Linux, `nim winRelease` cross-compiles the same
Windows x64 DLL.

Use `nim hostcheckKit word|access|powerpoint|outlook` with one host name to build its kit
in `dist/<host>/`. The kit includes a DLL, an importable VBA module and a `README.txt` for
that program. The run reports row and failure counts and the path to its results.
Use `nim hostcheckRead -- <file>` to read the returned report from any folder.

`nim acceptanceKit` builds the Excel acceptance kit with the same flags: the DLLs, one
workbook `Acceptance.xlsm` with its six modules inside, the `.bas` files, `README.txt` and
`KIT.txt` (the commit and each file's SHA-256), in `dist/NimAccept/` and
`dist/NimAccept-Excel.zip`; `NIMVBA_KIT_OUT=<folder> nim acceptanceKit` writes them into that
folder instead (an absolute path, or one relative to the project folder). The folder is not a
command argument: nim would read it as the project and never run the task. It then reopens the
zip and the workbook and fails on any file that differs from the build. A workbook saved in
Excel and copied back is safe from a rebuild; move it to build again.

`nim acceptanceRead <workbook>` prints the first sheet of a workbook saved after
`RunAcceptance`, whatever that sheet is named, as a table (Row, Result, Detail; numbers
with 17 significant digits) and one line counting each result. The first line names the
sheets read. It exits with 0 only when every row reads `ok` or `fact`; `--work` also
prints the second sheet. A returned workbook on any path, including one outside this
folder, is read with `python3 -X utf8 -B examples/acceptance/results.py <path> [--work]`,
run from the project folder.
`nim acceptanceRead` is that same reading for a workbook inside the project folder,
such as `dist/`. It starts the reader in Python's UTF-8 mode so diagnostics preserve UTF-8
workbook paths even under an ASCII locale.

---

## Project Layout

```
nimvba/
├── src/
│   ├── nimvba.nim            # what `import nimvba` gives
│   └── nimvba/
│       ├── cell.nim          # worksheet cell values
│       ├── types.nim         # the closed list of export types
│       ├── abi.nim           # run-time side of the stubs (Windows)
│       ├── marshal.nim       # reading, writing and mapping worksheet values (Windows)
│       ├── builtins.nim      # nimvba_about, nimvba_echo, nimvba_selfcheck (Windows DLL)
│       ├── selfcheck.nim     # the fixed values of the self-check
│       ├── registry.nim      # compile-time list of exports
│       ├── exports.nim       # {.vbaExport.}, {.vbaFormula.}, {.vbaMap.}
│       ├── codegen.nim       # the generated .bas and .json
│       ├── excelnames.nim    # Excel's worksheet function names
│       └── vbanames.nim      # names the VBA module can hold
├── tests/
│   ├── config.nims           # shared --path switch
│   ├── ttypes.nim            # type mapping
│   ├── texports.nim          # export macro and its list
│   ├── trefuse.nim           # compile-time refusals of export types
│   ├── tpublic.nim           # what `import nimvba` shows
│   ├── tcodegen.nim          # generated VBA module and manifest
│   ├── golden/               # their expected text
│   ├── tcell.nim             # worksheet cell values
│   ├── tdeps.nim             # dependency checker
│   ├── tformat.nim           # Nim file formatting
│   ├── tretry.nim            # child-start retry on error 1359
│   ├── ttester.nim           # tests of the runner
│   ├── ttesterwine.nim       # runner tests under Wine
│   ├── trunnercli.nim        # test and asan tasks
│   ├── tworkbook.nim         # workbook writer and reader (runs their Python tests)
│   ├── tkitcheck.nim         # the acceptance kit's check (runs its Python tests)
│   ├── tacceptread.nim       # nim acceptanceRead (runs its Python tests)
│   ├── tester.nim            # test runner
│   └── windows/              # Under Wine: stub ABI (tabi), export forms (tforms), the
│                             # example (tmylib), marshalling, nimvbacheck (tcheck),
│                             # the acceptance kit (taccept, tacceptkit), the Quick Start
│                             # (treadme)
├── examples/
│   ├── acceptance/           # the Excel acceptance kit (nim acceptanceKit)
│   ├── acceptance/book/      # writes an .xlsm with VBA modules; reads values back
│   └── mylib/                # the example
├── tools/                    # dependency checker and cross-compiler wrapper
│   ├── nimvbacheck.nim       # checks a DLL without Excel (Windows program)
│   └── nimvbacheck/          # its PE, manifest and conversion modules
├── deps/                     # local dependency checkouts
├── atlas.lock                # locked development dependencies
├── nim.cfg                   # project and dependency paths
├── nimvba.nimble
├── config.nims
└── README.md
```

---

## How It Works

### The `{.vbaExport.}` and `{.vbaFormula.}` Macros

`{.vbaExport.}` and `{.vbaFormula.}` are one typed macro: the compiler checks your proc
first and resolves every parameter and result type, so an alias or a `distinct` type is
followed to its base. The macro then

1. **checks the signature** against the closed list (`ExportTypes` in
   `nimvba/types`) and stops the compile at the proc's line on anything else;
2. **keeps your proc unchanged**, so Nim code and tests call it as usual;
3. **adds the stub** `<name>_<hash8>` (on Windows), described below;
4. **adds** the export to a compile-time list and, in a library build, writes the VBA
   module and the manifest of the list.

### The stub

Every export has one C signature:

```c
int32_t __stdcall <name>_<hash8>(<arguments>, VARIANT *result);
```

Numbers arrive by value, `bool` as an `int32` and text as a `const OLECHAR *` to a
BSTR's UTF-16 data (`StrPtr`), converted strictly to UTF-8. `result` arrives Empty.

| Status | Meaning | `result` holds |
|---|---|---|
| 0 | success | the value (Empty for a proc with no result) |
| 1 | an argument could not be used (invalid UTF-16 text; a cell of the wrong kind, `<proc>: <parameter>: row R, column C holds ...`; a shape the parameter cannot take) | `<proc>: <message>` |
| 2 | the proc raised an ordinary error, or its result or a write-back could not be delivered (a ragged table, a whole number too large for a cell, invalid UTF-8 text, a typed VBA array that cannot hold the new value) | `<proc>: <message>` |
| 3 | a bug Nim detected, or, built with `--noMain`, the starting thread called while the library starts | `<proc>: <message>` |

The stub starts the Nim runtime on the first call and reports every exception that
reaches it: a `CatchableError` as status 2, a Defect (an overflow, a division by zero, an
index or range error, a failed `assert`) as status 3. After either, the next call works.
What the failed call held when a Defect was caught is not freed. Building a DLL
(`--app:lib`) is a compile error at the exported proc when a Defect could not reach the
stub (`--panics:on`, `-d:nimPanics`, `--exceptions:quirky`), or when `overflowChecks`,
`boundChecks`, `rangeChecks`, `objChecks`, `fieldChecks` or `assertions` is off at that
proc, however it was turned off: `-d:danger`, `--checks:off`, a config file, or a
`{.push.}` above the proc. `-d:release` keeps all six and is the build to use. Nothing
else is checked. Code compiled with a check off gives a wrong result or ends Excel
instead of raising: a `{.push checks: off.}` inside a proc body, a helper module or a
dependency built that way. Nim has no check for the following, so they too give a wrong
result or end Excel: converting a `float` that is NaN or too large to an integer (test
the value first), a nil dereference, a stack overflow, `quit()`, and memory errors
through `cast`, `ptr` or C code. Built with `--noMain`, a call that the starting thread itself makes while the library
is starting (top-level code that calls back into the DLL) returns status 3 with the text
`<proc>: called while the library is starting`; a second thread calling meanwhile waits for
the start and then runs normally. Built without `--noMain`, Windows starts the runtime when
the DLL is loaded and such a call runs normally.

`<hash8>` is the FNV-1a hash of the resolved signature in eight hex digits: the form,
the name, each parameter's name, resolved type, shape, write-back and default, and the
result's type and shape. Changing any of those changes the symbol, so a declaration
written for the old signature no longer binds. An alias of the same base type does not.

### The built-in exports

Every nimvba DLL also exports `nimvba_about`, `nimvba_echo` and `nimvba_selfcheck`, with these
fixed names and the stub shape above, for a self-check: `nimvba_about(result)` gives
`built <date> <time>, nimvba <version>, Nim <version>, <debug|release>`,
`nimvba_echo(value, result)` returns an exact copy of any value a function can take, cell by
cell, in its shape, and `nimvba_selfcheck(probe, result)` compares a fixed array of values
with the same list in the DLL. The module's `MyLib_SelfCheck` calls
`nimvba_selfcheck`. They are not in the manifest. The build rules above are checked at your exported procs, so
a library that exports no proc of its own is not checked.

### The generated files

Building a library (`--app:lib`) writes, beside the output file and named after it
(`-o:out/MyLib.dll` gives `out/MyLib.bas` and `out/MyLib.json`), the whole files for
every exported proc (`{.vbaExport.}`, `{.vbaFormula.}` or `{.vbaMap.}`), with CRLF line
ends and ASCII text. A non-ASCII character of
a doc comment is `?` in the module and a `\uXXXX` escape in the manifest.
The files are written while the compiler runs, so a build that fails afterwards can leave
fresh files beside an older DLL. Such a module refuses to bind to a DLL it does not match
(error 20002, naming the function); where no signature changed, it binds to the older DLL
and runs that DLL's code until the build succeeds.

`MyLib.bas` is a VBA module named `MyLib`: private `Declare`s of the stubs and a public
`Function` or `Sub` per export, carrying its doc comment. Those, and the helpers, are
under `#If Win64`. The `#Else` repeats each public name, including `MyLib_Put` and
`MyLib_SelfCheck` and
`MyLib_Unload`, as a `Variant` stub that only raises 20001, so
32-bit Excel compiles the module and every public call fails with the text below. On
first use the 64-bit procedures load
`MyLib.dll` from the workbook's folder; for a workbook opened from OneDrive or SharePoint
(its folder is a web address) it looks under the local OneDrive folders at the same path.
It raises these VBA errors, with source `MyLib`:

| Number | When |
|---|---|
| 20001 | the DLL is missing or cannot be located, its path is 260 characters or longer, Excel is 32-bit, the file is not a 64-bit library, a copy from another folder is already loaded, or the DLL was replaced while Excel ran and VBA still holds the old copy |
| 20002 | the module does not match the DLL; the message names the functions |
| 20003 | the proc failed, an argument was wrong, a Range has more than one area, or a `{.vbaExport.}` function is called from a cell (`<name> cannot be used in a cell: it is not marked vbaFormula`) |

A call of a library function clears `Err`, so read `Err` before the next call.

It also has `MyLib_Put anchor, value` (writes a scalar, a list as one row or a table with
`Value2`), `MyLib_Unload` (frees the DLL so it can be rebuilt) and `MyLib_SelfCheck()`, which
passes fixed values to the DLL and returns its answer: `ok, nimvba <version>`, or the first
value that did not arrive as sent.

`MyLib.json` lists `host`, `dll`, `module`, the `nimvba` version and, per export, its name,
symbol, form, `cell`, doc comment, parameters (Nim and VBA type, write-back, default),
result and VBA signature.

A name the module cannot hold is a compile error: a DLL name that is not a VBA identifier
of at most 31 characters, or that is a name used in a host's folder lookup (`ThisWorkbook`,
`MacroContainer`, `CodeProject`, `ActivePresentation` or `Environ`), and an export or parameter that is a VBA keyword, a cell
reference such as `A1` or `R1C1`, a name the module itself uses (including a name starting
`nv_`, `nvc_`, `nvs_` or `nvl_`, and the word `Mid`, which its code uses), or equal to another
when case is ignored.
The keywords are the words Excel for Microsoft 365 (64-bit) rejected as a variable,
parameter and procedure name in December 2026, plus every name beginning `VB_`.
`nim check --app:lib` refuses these too; without `-o` there is no DLL name yet, so the
rules about the DLL's name (including a procedure named after it, such as `MyLib_Put`)
wait for the build.

## Dependencies

| Package | Purpose |
|---|---|
| [winim](https://github.com/khchen/winim) ≥ 3.9.0 | SAFEARRAY / COM Variant ABI, BSTR |

The development checkout uses the winim commit in `atlas.lock`. Nimble and
Atlas can also resolve winim when installing nimvba as a dependency.

---

## Limitations

- **Windows x64 only** for DLL execution.  Nim source compiles on Linux
  (useful for CI), but the DLL only loads on Windows.
- **No exception propagation** — the stub catches what your proc raises, Defects
  included, and returns status 2 or 3 with its message. What Nim has no check for (a nil
  dereference, a stack overflow, `quit()`) gives a wrong result or ends Excel.
- **64-bit Office required** for `LongLong` parameters.
- **VBA hosts** — see [Other Office programs](#other-office-programs) for build options, DLL folders and verification status.

---

## Contributing

Pull requests are welcome. Please run `nim test` before submitting.

---

## License

MIT — see [LICENSE](LICENSE).
