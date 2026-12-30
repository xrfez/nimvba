# Find a fault, and check a DLL without Excel

This page starts where [Getting started](getting-started.md) ends.
You will find out why a function gives a wrong answer, and check the DLL and its module without Office.

## Why is my function wrong?

Try these in order. The first costs least.

### 1. Call it from Nim

An export is still an ordinary proc. No DLL and no Excel are needed.
A proc needs Nim's `*` after its name for another file to import it, as `wordCount*` has;
the DLL does not need it.
Save this beside `mytool.nim` as `trymytool.nim`:

```nim
import mytool

echo wordCount("from nim to excel")
```

```sh
nim c -r trymytool.nim
```

The last line is the answer:

```text
4
```

### 2. Call the DLL with nimvbacheck

This step tries the DLL itself, so the VBA around it is out of the picture.
First [get the tool](#get-the-tool), and build `MyTool.dll` from `mytool.nim`.
Copy `nimvbacheck.exe` into the same folder.
Save the arguments there as `args.json`:

```json
["from nim to excel"]
```

On Windows:

```bat
nimvbacheck.exe MyTool.dll call wordCount @args.json
```

On Linux:

```sh
wine nimvbacheck.exe MyTool.dll call wordCount @args.json
```

It prints:

```json
{"status":0,"result":4}
```

To see a value on the way, raise an error with it, or return it.
An `echo` in the DLL shows nothing in Excel. nimvbacheck shows it as `output`.
Change `mytool.nim` to this and build the DLL again:

```nim
import std/[math, strutils]
import nimvba

proc hypotenuse*(a, b: float64): float64 {.vbaFormula.} =
  ## The long side of a right triangle.
  sqrt(a * a + b * b)

proc wordCount*(text: string): int32 {.vbaExport.} =
  ## The number of words, for VBA code.
  let words = text.splitWhitespace
  echo "words: ", words
  raise newException(ValueError, "words: " & $words)
```

The same call line now fails, with exit code 1, and prints:

```json
{"status":2,"error":"wordCount: words: @[\"from\", \"nim\", \"to\", \"excel\"]","output":"words: @[\"from\", \"nim\", \"to\", \"excel\"]\n"}
```

You can also write a value to a file with `writeFile`. Give it a full path, such as one in your workbook's folder.

### 3. Call it in Excel

1. Replace the workbook's `MyTool.dll` with the new one, as Getting started shows under "Change the code".
2. In the Immediate window, type `?MyTool_SelfCheck` and press Enter.
3. Type `?wordCount("from nim to excel")` there and press Enter.

Excel shows the error's number, `20003`, and its text, which starts with `wordCount: words:`.
When you have found the fault, put your own function back and build again.

## Get the tool

nimvbacheck is a 64-bit Windows program in nimvba's repository.
You build it in a clone, set up as in [the example's build](../../examples/mylib/README.md#build).

On Windows, run in the clone:

```bat
nim c -o:bin/nimvbacheck.exe tools/nimvbacheck.nim
```

On Linux, Zig builds it and [Wine](https://www.winehq.org/) runs it.
Check Wine first:

```sh
wine --version
```

It prints a line like `wine-10.0`. Then run in the clone:

```sh
nim winCheck
```

Both ways write `bin/nimvbacheck.exe`.

## Check a DLL and its module

This is for CI: no Office is needed, and a failed check gives a non-zero exit code.
The check reads the DLL, `MyTool.json` beside it, the module, and your own VBA.
Save your VBA beside the DLL as `Mine.bas`:

```vba
Sub CheckWords()
    Debug.Print wordCount("from nim to excel")
End Sub
```

On Windows:

```bat
nimvbacheck.exe MyTool.dll --bas MyTool.bas --usage Mine.bas
```

On Linux:

```sh
wine nimvbacheck.exe MyTool.dll --bas MyTool.bas --usage Mine.bas
```

A good answer has `"ok":true` and exit code 0:

```json
{"dll":"MyTool.dll","manifest":"MyTool.json","exports":[{"name":"hypotenuse","symbol":"hypotenuse_e95dbe83","status":"ok","cell":true},{"name":"wordCount","symbol":"wordCount_b3d4cb8e","status":"ok","cell":false}],"bas":{"file":"MyTool.bas","module":"MyTool","aliases":3},"usage":{"file":"Mine.bas","calls":1},"ok":true}
```

Now a bad one. Save this as `Bad.bas`; it calls a procedure that the module does not have:

```vba
Sub CheckWords()
    MyTool_Reload
End Sub
```

On Windows:

```bat
nimvbacheck.exe MyTool.dll --bas MyTool.bas --usage Bad.bas
```

On Linux:

```sh
wine nimvbacheck.exe MyTool.dll --bas MyTool.bas --usage Bad.bas
```

It prints this, with exit code 1:

```json
{"dll":"MyTool.dll","manifest":"MyTool.json","exports":[{"name":"hypotenuse","symbol":"hypotenuse_e95dbe83","status":"ok","cell":true},{"name":"wordCount","symbol":"wordCount_b3d4cb8e","status":"ok","cell":false}],"bas":{"file":"MyTool.bas","module":"MyTool","aliases":3},"usage":{"file":"Bad.bas","calls":1},"ok":false,"errors":[{"message":"Bad.bas line 2: MyTool_Reload is not declared in MyTool.bas","file":"Bad.bas","export":"MyTool_Reload","line":2}]}
```

| Exit code | Meaning |
|---|---|
| 0 | All is good. |
| 1 | A check failed, a call was refused or returned an error, or the DLL crashed or was stopped. |
| 2 | A usage error, a file that cannot be read, or a fault in the tool itself. |

## Reference

### Commands

```text
nimvbacheck <dll> [--manifest FILE] [--timeout SECONDS]
nimvbacheck <dll> [--manifest FILE] [--timeout SECONDS] call <export> ['<JSON array>'|@<file>]
nimvbacheck <dll> [--manifest FILE] [--timeout SECONDS] --bas <module> [--usage <your module>]
```

- The first form loads the DLL and reports each export `ok` or `missing`, with its `cell`. A forwarded symbol is `ok`: a VBA `Declare` follows it.
- Loading a DLL runs its start code. Check only a DLL you trust.
- `--manifest` names a manifest other than `<Name>.json` beside the DLL.
- A file that is 32-bit, not a PE file or not a DLL is reported before any load.
- The tool prints one JSON object on standard output.
- Each entry of `errors` has a `message`, and `file`, `export` and `line` when they apply.

### Arguments and results as JSON

| VBA type | JSON argument |
|---|---|
| `Integer`, `Long`, `LongLong`, `Byte` | a whole number in that type's range |
| `Single`, `Double` | a number |
| `Boolean` | `true` or `false` |
| `String` | text; `null` passes `vbNullString` |
| `Variant` | `null` (Empty), a number, text, `true`, `false`, `{"error":2015}` or an array |

- In a `Variant`, an array is a 1-D array from 0. An array of equally long arrays is a 2-D one from (1, 1).
- A missing trailing argument takes the parameter's `default`. A parameter without one is required.
- A wrong count or kind of argument, or a `default` that is not VBA literal text, is refused before the DLL is loaded.
- A result prints the same way: text as UTF-8, arrays by rows, Empty as `null`, a worksheet error as `{"error":2015}`.
- Another error value prints as `{"scode":N}`, and a type with no JSON form as `{"vartype":N}`.
- A write-back parameter's new value prints under `writeBack`.
- A result whose type differs from the manifest's `result` is an error.
- A call that raises prints `{"status":2,"error":"..."}`.
- Arguments that are not valid UTF-8 are refused with exit code 2, and the message names the byte.
- A lone surrogate is refused: `"\ud800"` as not JSON (exit code 2), `"\udc00"` as not UTF-8 (exit code 1). `"\\ud800"` is six ordinary characters.
- Under Wine, put non-ASCII or long arguments in `@<file>`, or set a UTF-8 locale.

### Time limit, crashes and output

- A command that takes longer than `--timeout` seconds (60 unless given) is stopped.
- A crash, or a DLL that ends the process, prints `"status":"crash"` with the exit code, such as `0xC0000005 (access violation)`. The exit code of the tool is 1.
- If the process ends with a code above 2 after its answer, the crash object holds the answer as `finished`.
- What the DLL printed appears as `output`: its first 2,000 bytes, with `?` for bytes that are not UTF-8.

### What `--bas` checks

- The module is ASCII, with CRLF line ends and lines under 1,024 characters.
- Its header fits the manifest's `host`, and `Attribute VB_Name` is the DLL's base name.
- Each `Alias` of a `Declare` of this DLL is a symbol of the DLL and of the manifest.
- A symbol that starts with `nimvba_` is nimvba's own: it only has to be in the DLL.
- Every export has a `Declare` with the right parameters, `ByVal` or `ByRef`, types and `As Long`.
- Each `Public` procedure of an export matches `vbaSignature`, and its result type matches `result`.
- In a module for Excel, a function with `"cell": false` first refuses a call from a cell, and no other procedure does.

### What `--usage` checks

- Each call to a `Public` procedure of the module passes an allowed number of arguments.
- A `name:=` argument must exist, appear once, and not be followed by a positional one.
- A required parameter must not be left out.
- A call that looks like the library's (`MyTool_...`, `MyTool.name` or an export) must be declared.
- A call inside the bounds of `Dim` or `ReDim` is checked too.
- An export may be named `error`, `step`, `lib`, `alias` or `ptrsafe`: `On Error`, the `Step` of a `For` and the words of a `Declare` are not calls.
- A one-argument `Error` statement is VBA's own. To check an export named `error`, write `Call error(5)` or `MyTool.error 5`.

It reads text and is not a VBA parser. It handles continued lines, comments, strings, `:`, one-line `If` and names hidden by a variable. It cannot see:

- calls inside a `With` block (`.name`);
- late-bound calls: `Application.Run`, `CallByName`, calls through an object variable;
- `<Other>.<name>` for another module name;
- which `#If` branch applies: both are read;
- a comment continued onto the next line with ` _`, which is read as code.

A procedure of your own with the name of one of the module's is taken for the module's.
A line label with the name of an export is read as a call of it: give the label another name.

### The manifest

| Field | Meaning |
|---|---|
| `host` | required: `excel`, `word`, `access`, `powerpoint`, `outlook` or `other` |
| `exports` | required: an array, one entry for each export |
| `name`, `symbol` | required: the VBA name and the DLL symbol |
| `form` | required: `function`, `sub` or `map` |
| `cell` | required, `true` or `false`: may a worksheet cell use it |
| `params` | each has `name`, `nim` and `vba` (required), `writeBack` and `default` |
| `params[].writeBack` | `true` only for a `Variant` parameter |
| `params[].default` | VBA literal text, such as `2`, `True` or `"text"`; `""` for none |
| `doc`, `result`, `vbaSignature` | the doc comment, the result's types or `null`, the VBA header |

## If it does not work

- `nimvbacheck could not start its child process: error …`
  Run it on Windows 8 or later, or Wine, where a program may put a child in a job. The tool always runs the DLL in one, so every command answers this, with exit code 2.
- `… is not a Windows DLL: it does not start with the MZ header`
  Name the DLL, not another file.
- `… cannot read the DLL (…)`
  Check the path. Run the command in the DLL's folder.
- `… did not load: error …`
  Read the Windows error after it. Put the DLLs that yours needs beside it.
- `… has no export …; it lists …`
  Use a name from the list. Names are case-sensitive.
- `… takes 2 arguments (a, b), got 1 …`
  Give one JSON value for each parameter.
- `… expected text (String) or null, got 5 …`
  Write the value as the parameter's type needs it: here `"5"`.
- `… is not declared in …`
  Correct the name in your VBA, or import the module built with this DLL.
- `…: the module is stale, import the generated MyTool.bas again`
  Do that. The module was built from another signature.
- `no result within 60 s: the command was stopped`
  Look for a loop that does not end. If the work is only slow, give a larger `--timeout`.
- `the DLL ended the process before a result: exit code …`
  The DLL crashed or quit. Call the proc from Nim, as in step 1.

## Where to go next

- [Passing values](pass-values.md): what each VBA value becomes in Nim.
- [Architecture](../architecture.md#the-checker): how the checker works inside.
