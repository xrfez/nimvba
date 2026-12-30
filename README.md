# nimvba

> **Write idiomatic Nim. Call it from Excel.**

New here or looking for something? [docs/index.md](docs/index.md) lists where to read about each goal.

nimvba is a Nim library that eliminates the boilerplate of building Windows DLLs
callable from VBA/Excel.  One pragma on an ordinary Nim proc — `{.vbaExport.}` (VBA),
`{.vbaFormula.}` (VBA and worksheet cells) or `{.vbaMap.}` (per-cell mapping) — checks its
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
([Other Office programs](docs/guide/hosts.md), [Limitations](#limitations)).

---

## Why nimvba?

- **One pragma, an ordinary proc** — it leaves your proc as written (callable and
  testable from Nim) and adds an exported stub beside it.
- **A closed list of types, checked at compile time** — numbers, `bool` and `string`;
  anything else is a compile error at the proc's line that says what is supported.
- **Failures are values, not crashes** — every stub returns a status; when your proc
  raises, or overflows or indexes out of bounds, VBA gets the status and the message
  text, and the next call works.
- **No start-up call** — the Nim runtime starts automatically.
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

- Nim 2.2 or newer (`nimvba.nimble` records the requirement) that builds and runs a program: the check in [Getting started](docs/guide/getting-started.md#what-you-need) tells. The contributor image uses Nim 2.4.4, the version nimvba is tested with.
- On Linux also [Zig](https://ziglang.org/), with `zig` on `PATH`.
- [Git](https://git-scm.com/), which Nimble and Atlas use to fetch the repository.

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

[Getting started](docs/guide/getting-started.md) takes you from an empty folder to a
function called in Excel, on Windows or Linux.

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

`ok, nimvba <version>` is the good answer, as in
[Getting started](docs/guide/getting-started.md#put-it-into-excel). Otherwise the answer is one line naming the first value that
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

## Worksheet functions

See the [Worksheet cells guide](docs/guide/worksheet.md) for choosing a pragma,
returning results over a range, and handling mixed worksheet values.

---

## Passing values

Use [Passing values between VBA and Nim](docs/guide/pass-values.md) to choose types,
pass ranges and dates, set optional arguments and write results to a sheet.

## Updating VBA variables

Use [Write-back with `var` parameters](docs/guide/write-back.md) to change a VBA
variable from Nim and put the new values back on a sheet.

---

## Initialisation Pattern

With `--noMain`, the first call starts the Nim runtime. A second thread waits
until start-up finishes. If top-level code calls back into the DLL on the starting
thread, the call returns status 3 with `<proc>: called while the library is starting`.

Without `--noMain`, Windows starts the runtime when it loads the DLL. A call
back into the DLL on the loading thread runs normally.

Calls come from Excel's
main thread, which makes every VBA call
into the DLL. A call from another thread is not supported beyond not corrupting that
start.

### Threads inside one call

An export may start threads of its own (`std/typedthreads`) when it joins every one of them
before it returns; Office waits in the call as in any other. They are Nim's threads: nimvba
catches what the export's own thread raises and nothing a worker raises.

- An exception that leaves a worker ends Office at once, with the workbook unsaved, a bug
  (a `Defect`) too. Wrap each worker's whole body in `try` and `except Exception`, write the
  message into the worker's job, and raise it from the export after the join.
- A worker writes an error it expects into its job and does not raise it.
- With Nim 2.4.4 every thread started leaves one Windows handle until Office closes, and a
  worker that caught an exception 16 KB of memory. A macro that works on a big table for a
  second never feels that. A function in ten thousand cells does: each recalculation starts
  its threads again for every cell, and a day of it leaves millions of handles.

```nim
## Start and join worker threads inside a single call.
import std/typedthreads
import nimvba

type RowJob = object
  source, dest: ptr seq[seq[float64]]
  first, stop: int
  failed: bool
  error: string

template reportTo(job, body: untyped) =
  ## Runs a worker's `body` and writes whatever it raises into `job`.
  try:
    body
  except Exception as e:
    # The last net, for bugs: an exception that leaves a worker, a Defect too, ends Office
    # with the workbook unsaved.
    job.failed = true
    job.error = e.msg

proc doubleRows(job: ptr RowJob) {.thread.} =
  reportTo job:
    for row in job.first ..< job.stop:
      for col in 0 ..< job.source[][row].len:
        job.dest[][row][col] = job.source[][row][col] * 2

proc doubleTable(
    rows: seq[seq[float64]], workers: int32
): seq[seq[float64]] {.vbaExport.} =
  ## Doubles each cell using at most `workers` threads, with one slice of rows per worker.
  ## Raises ValueError if `workers` is less than one or a worker reports an error.
  if workers < 1:
    raise newException(ValueError, "workers must be positive")

  result = newSeq[seq[float64]](rows.len)
  for i in 0 ..< rows.len:
    result[i] = newSeq[float64](rows[i].len)

  let count = min(int(workers), rows.len)
  var threads = newSeq[Thread[ptr RowJob]](count)
  var jobs = newSeq[RowJob](count)
  var first, started = 0
  try:
    for i in 0 ..< count:
      let stop = first + (rows.len - first) div (count - i)
      # The input stays read-only and each worker writes its own preallocated rows.
      jobs[i] = RowJob(source: addr rows, dest: addr result, first: first, stop: stop)
      createThread(threads[i], doubleRows, addr jobs[i])
      inc started
      first = stop
  finally:
    # Join the workers already started even if creating another thread fails.
    for i in 0 ..< started:
      joinThread(threads[i])
  for job in jobs:
    if job.failed:
      raise newException(ValueError, job.error)
```

---

## Building for Release

See [Build a release and give the workbook to someone](docs/guide/release.md).

---

## Other Office programs

See [Call Nim from other VBA programs](docs/guide/hosts.md) for Word, Access, PowerPoint,
classic Outlook, and other 64-bit VBA programs.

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

[Find a fault, and check a DLL without Excel](docs/guide/check-dll.md) shows how to call a DLL
and check its module with `tools/nimvbacheck.nim`, without Office.

---

## Development

Use Git and Nim 2.4.4, the tested compiler version.

```sh
nim depsSync
nim depsCheck
nim test
nim docs
```

Use `-d:release` for DLL builds. `-d:danger` or a required check switched off causes a compile error at the exported proc. Memory errors can also end the program. See [Limitations](#limitations) for other failures Nim cannot catch.

See [Build and test](docs/architecture.md#build-and-test) for contributor setup, test options and Office kits. On Linux, `nim winRelease` builds the example DLL with Zig and Bash.

`nim test` gives each test file 900 seconds by default. Set `--timeout:SECONDS` after the test names or `all` to change the limit.

---

## The generated files

Building a library (`--app:lib`) writes, beside the output file and named after it
(`-o:out/MyLib.dll` gives `out/MyLib.bas` and `out/MyLib.json`), the whole files for
every exported proc (`{.vbaExport.}`, `{.vbaFormula.}` or `{.vbaMap.}`), with CRLF line
ends and ASCII text. In the module, doc comment tabs become spaces and non-ASCII
characters become `?`. The manifest preserves the comment with JSON escapes.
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

A DLL name must be a non-keyword VBA identifier of at most 31 characters. Names used
in host folder lookups (`ThisWorkbook`, `MacroContainer`, `CodeProject`,
`ActivePresentation` and `Environ`) are reserved. A DLL name that hides a VBA name
used by its generated module also causes a compile error. For example, every host's
module calls `Left`, and the Excel module uses `Range`.
An export or parameter name causes a compile error if it is a VBA keyword, a cell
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
- **Start-up and memory** — an unhandled exception in top-level code or a failed Nim
  memory allocation ends Office. Load files and settings inside a proc so a failure
  becomes a VBA error. Check sizes from cells before allocating memory.
- **64-bit Office required** for `LongLong` parameters.
- **VBA hosts** — see [Other Office programs](docs/guide/hosts.md) for build options, DLL folders and verification status.

---

## Contributing

Pull requests are welcome. Please run `nim test` before submitting.

---

## License

MIT — see [LICENSE](LICENSE).
