# nimvba

> **Write idiomatic Nim. Call it from Excel.**

nimvba is a Nim library that eliminates the boilerplate of building Windows DLLs
callable from VBA/Excel.  A single pragma — `{.vbaExport.}` — handles the
C-ABI pragmas, SAFEARRAY marshalling, and `generateVbaModule` writes a
ready-to-import `.bas` file alongside your compiled DLL.

```
Excel  ←────────────────────────────────────────────────────────→  Nim DLL
Cells  →  VBA reads range  →  calls DLL function  →  Nim crunches  →  result
```

Excel is slow for heavy computation.  VBA is faster but still interpreted.
Nim compiles to native machine code and is called directly from VBA via a
standard Windows `Declare PtrSafe` interface — **no COM, no add-in SDK needed**.

---

## Why nimvba?

- **One pragma, no boilerplate** — `{.vbaExport.}` rewrites the signature,
  adds `exportc`/`dynlib`/`stdcall`, and registers the VBA `Declare` line.
- **`seq[T]` straight through** — no `ptr UncheckedArray[T]` + length pairs.
  Write `seq[float64]`; the macro handles the SAFEARRAY ABI automatically.
- **Excel range round-trips** — `seq[seq[T]]` maps to a worksheet range.
  Read from VBA, crunch in Nim, write the result straight back to a range.
- **`.bas` file generated at compile time** — `generateVbaModule("MyLib.bas")`
  runs during compilation.  No separate post-build step, no manual `Declare`
  maintenance.
- **`{.raises: [].}` enforced** — the macro injects this pragma on every
  exported proc so the compiler verifies that no exception escapes the DLL
  boundary.
- **`func` and `proc` both supported** — the macro accepts either keyword.

---

## Installation

### Via Nimble

```sh
nimble install nimvba
```

### Via Atlas (recommended for reproducible builds)

```sh
atlas use nimvba
```

Atlas clones all dependencies (including winim) into a local `deps/` folder and
updates `nim.cfg` automatically.

---

## Quick Start

### 1 — Write your DLL source

```nim
# mylib.nim
import nimvba
import std/sequtils

setVbaDllName("MyLib.dll")   # name embedded in every Declare statement
nimvbaSetup()                # injects nimvbaInit / nimvbaDeinit exports

# Scalar
proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  a + b

# func works identically to proc at the DLL boundary
func nimSquare*(x: float64): float64 {.vbaExport.} =
  x * x

func mean(data: openArray[float64]): float64 =
  for x in data: result += x
  result /= float64(data.len)

# 1-D array → scalar
proc nimMean*(data: seq[float64]): float64 {.vbaExport.} =
  mean(data)

# 1-D array → 1-D array
proc nimNormalize*(data: seq[float64]): seq[float64] {.vbaExport.} =
  let average = mean(data)
  data.mapIt(it - average)

# Excel range round-trip (2-D)
proc nimDoubleRange*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  result = grid
  for row in result.mitems:
    for cell in row.mitems: cell *= 2.0

generateVbaModule("MyLib.bas")   # written during compilation
```

### 2 — Compile

```bat
nim c --app:lib --noMain --mm:orc -d:release -o:MyLib.dll mylib.nim
```

`MyLib.bas` is written to disk alongside the DLL during this step.

### 3 — Import into Excel

1. Open the VBA IDE (`Alt-F11`).
2. `File → Import File…` → select `MyLib.bas`.
3. Copy `MyLib.dll` into the **same folder** as your workbook.

### 4 — Call from VBA

```vba
Private Sub Workbook_Open()
    nimvbaInit          ' initialise the Nim runtime (a repeat call is harmless)
End Sub

Sub Demo()
    ' Scalar call
    Debug.Print nimAdd(3, 4)      ' → 7
    Debug.Print nimSquare(5#)     ' → 25.0

    ' 1-D array call
    Dim arr(0 To 3) As Variant
    arr(0) = 1.0 : arr(1) = 2.0 : arr(2) = 3.0 : arr(3) = 4.0
    Dim data As Variant : data = arr
    Debug.Print nimMean(data)      ' → 2.5

    ' Round-trip an entire range
    Dim grid As Variant
    grid = Range("A1:D10").Value
    Range("F1:I10").Value = nimDoubleRange(grid)
End Sub
```

---

## Array and Range API

### 1-D arrays — `seq[T]`

Declare the parameter as `seq[T]`.  VBA passes the array as a `Variant`
containing a SAFEARRAY; Nim receives a typed `seq[T]`.

```nim
proc nimSumInts*(nums: seq[int32]): int32 {.vbaExport.} =
  for x in nums: result += x

proc nimScaleDoubles*(data: seq[float64], factor: float64): seq[float64] {.vbaExport.} =
  data.mapIt(it * factor)
```

```vba
Dim nums(0 To 4) As Variant
nums(0) = 1 : nums(1) = 2 : nums(2) = 3 : nums(3) = 4 : nums(4) = 5
Dim v As Variant : v = nums
Debug.Print nimSumInts(v)          ' → 15
Range("B1:B5").Value = nimScaleDoubles(v, 2.5)
```

### 2-D ranges — `seq[seq[T]]`

Use `seq[seq[T]]` for a worksheet range.  VBA's `Range.Value` returns a 2-D
Variant array which is unpacked automatically.

```nim
proc nimZScore*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  # normalise each column to zero mean / unit variance
  ...
```

```vba
Dim data As Variant : data = Range("A1:F50").Value
Range("H1:M50").Value = nimZScore(data)
```

### Mixed worksheet cells in Nim

Import `nimvba/cell` to use `Cell` in a pure Nim callback. Build values with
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

On 64-bit Windows, import `nimvba/worksheet` and call `mapWorksheetCells(addr value, transform)`
with a nonraising `Cell -> Cell` callback. A scalar yields a scalar. A rectangular Variant
array yields a one-based array with the same rows and columns. The input stays borrowed,
and the caller owns the result and releases it with `VariantClear`. An unsupported value,
including an object anywhere in the input, yields one scalar Excel `#VALUE!` error.

### Raw Variant — `VbaVariant`

When you need full COM Variant flexibility (mixed types, arrays, IDispatch),
use `VbaVariant` with the `varKind` dispatcher:

```nim
proc nimDescribe*(v: VbaVariant): VbaVariant {.vbaExport.} =
  try:
    case v.varKind
    of vvLong:   toVbaVariant(fmt"Long: {v.asInt32}")
    of vvDouble: toVbaVariant(fmt"Double: {v.asFloat64}")
    of vvString: toVbaVariant(fmt"String: {v.asString}")
    of vvArray:
      let s = asSeq[float64](v)   # ← explicit generic, see Gotchas
      toVbaVariant(fmt"Array({s.len} elements)")
    else:        toVbaVariant(v.varTypeName)
  except CatchableError:
    toVbaVariant("Error")
```

| Helper | Description |
|---|---|
| `v.varKind` | Runtime type tag (`VbaVarKind` enum) |
| `v.varTypeName` | Human-readable type name string |
| `v.isEmpty` | `true` for `VT_EMPTY` or `VT_NULL` |
| `v.isArray` | `true` when the Variant wraps a SAFEARRAY |
| `v.asInt32` | Extract `Long` |
| `v.asFloat64` | Extract `Double` |
| `v.asBool` | Extract `Boolean` |
| `v.asString` | Extract `String` |
| `asSeq[T](v)` | Extract 1-D SAFEARRAY as `seq[T]` — explicit call form |
| `asGrid[T](v)` | Extract 2-D SAFEARRAY as `seq[seq[T]]` — explicit call form |
| `toVbaVariant(x)` | Wrap scalar / seq / grid into `VbaVariant` |

**`VbaVarKind` enum values:**

| Value | COM type | VBA type |
|---|---|---|
| `vvEmpty` | VT_EMPTY | uninitialised |
| `vvNull` | VT_NULL | database NULL |
| `vvBool` | VT_BOOL | Boolean |
| `vvByte` | VT_UI1 | Byte |
| `vvInteger` | VT_I2 | Integer |
| `vvLong` | VT_I4 | Long |
| `vvSingle` | VT_R4 | Single |
| `vvDouble` | VT_R8 | Double |
| `vvCurrency` | VT_CY | Currency |
| `vvDate` | VT_DATE | Date |
| `vvString` | VT_BSTR | String |
| `vvArray` | VT_ARRAY flag | SAFEARRAY of any type |
| `vvUnknown` | anything else | — |

---

## ⚠ Gotchas

These are the most common pitfalls when working with nimvba.

### 1 · `try/except` is mandatory in `VbaVariant` procs

The macro injects `{.raises: [].}` on every exported proc.  Extractors like
`v.asInt32`, `v.asFloat64`, `v.asString`, and `v.asBool` can raise
`VariantConversionError`.  If you call them in a `{.vbaExport.}` proc you
**must** wrap the body in `try/except CatchableError` or the code will not
compile.

```nim
# WON'T COMPILE — asFloat64 can raise but the proc is .raises:[]
proc bad*(v: VbaVariant): VbaVariant {.vbaExport.} =
  toVbaVariant(v.asFloat64 * 2.0)

# Correct — catches any conversion error and returns a safe default
proc good*(v: VbaVariant): VbaVariant {.vbaExport.} =
  try:
    toVbaVariant(v.asFloat64 * 2.0)
  except CatchableError:
    toVbaVariant(0.0)
```

### 2 · Use `asSeq[T](v)` — not `v.asSeq[T]`

Inside a `{.vbaExport.}` macro body the UFCS form `v.asSeq[float64]` fails to
instantiate the generic parameter `T`.  Always use the explicit call form:

```nim
# FAILS to compile inside vbaExport — T cannot be instantiated
let s = v.asSeq[float64]

# Correct
let s = asSeq[float64](v)
```

Same rule applies to `asGrid[T](v)`.

### 3 · Nim exceptions must not cross the DLL boundary

`{.raises: [].}` is enforced on every exported proc.  Any code path that can
raise — including `seq` operations, `string` formatting, or your own helpers —
must be wrapped:

```nim
proc nimProcess*(data: seq[float64]): seq[float64] {.vbaExport.} =
  try:
    data.mapIt(it * 2.0)   # mapIt / closures can raise in some circumstances
  except CatchableError:
    @[]
```

For purely computational procs with no string or I/O calls this is usually not
an issue in practice.

### 4 · `bool` maps to `Long` in VBA, not `Boolean`

VBA `Boolean` and Nim `bool` have different ABI representations.  nimvba maps
`bool` to `Long` (0 = false, non-zero = true) for reliability.  In VBA, test
the return value with `<> 0` rather than `= True`:

```vba
If nimIsPositive(-1) <> 0 Then Debug.Print "positive"
```

### 5 · `v.vt` is not a struct field — use `varKind` instead

In winim, `vt` on a `VARIANT` is a proc, not a struct field.  Accessing `v.vt`
directly works in regular Nim code but is not accessible from outside the module
where it is defined.  Always use `v.varKind` or `v.varTypeName` in your own
code.

---

## Type Mapping Reference

| Nim type | VBA type | Passing |
|---|---|---|
| `int32` / `cint` | `Long` | `ByVal` |
| `int64` / `clonglong` | `LongLong` | `ByVal` |
| `int16` / `cshort` | `Integer` | `ByVal` |
| `uint8` / `byte` | `Byte` | `ByVal` |
| `float32` / `cfloat` | `Single` | `ByVal` |
| `float64` / `cdouble` | `Double` | `ByVal` |
| `bool` | `Long` (0/≠0) | `ByVal` |
| `string` / `cstring` | `String` | `ByRef` |
| `seq[T]` | `Variant` (1-D SAFEARRAY) | `ByRef` |
| `seq[seq[T]]` | `Variant` (2-D SAFEARRAY) | `ByRef` |
| `VbaVariant` | `Variant` | `ByVal` |
| `ptr SomeStruct` | `LongPtr` | `ByRef` (UDT) |

### Passing structs (UDTs)

Define a matching `Type` in VBA for every Nim `object`:

```nim
type Point {.bycopy.} = object
  x*, y*: int32

proc nimDistance*(a, b: ptr Point): float64 {.vbaExport.} =
  let dx = float64(b[].x - a[].x)
  let dy = float64(b[].y - a[].y)
  sqrt(dx*dx + dy*dy)
```

```vba
Public Type TPoint
    X As Long
    Y As Long
End Type

Declare PtrSafe Function nimDistance _
    Lib "MyLib.dll" (ByRef A As TPoint, ByRef B As TPoint) As Double
```

---

## Initialisation Pattern

Every DLL must initialise the Nim runtime before any exported procedure is
called.  `nimvbaSetup()` injects two procs into the DLL:

| Proc | When to call from VBA |
|---|---|
| `nimvbaInit` | Before any other Nim function (e.g. `Workbook_Open`) |
| `nimvbaDeinit` | When the workbook closes (`Workbook_BeforeClose`) |

```vba
Private Sub Workbook_Open()
    nimvbaInit
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    nimvbaDeinit
End Sub
```

Only the first `nimvbaInit` initialises the runtime. A repeat call returns at
once and keeps the DLL's state, so a workbook can call it again after it is
reopened or VBA is reset while Excel keeps the DLL loaded. `nimvbaDeinit`
releases COM objects and collects memory but leaves the runtime initialised:
exported functions keep working, and a later `nimvbaInit` does nothing. The
movable Basic demo calls `nimvbaDeinit` after every run and keeps using the
DLL; that is safe because the runtime stays up. Both calls are meant for
Excel's main thread, which makes every VBA call into the DLL.

---

## Building for Release

```bat
nim c ^
  --app:lib ^
  --noMain ^
  --mm:orc ^
  -d:release ^
  --opt:speed ^
  -o:MyLib.dll ^
  mylib.nim
```

Or use a nimble task:

```sh
nimble example_basic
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

## Examples

| Example | Description |
|---|---|
| [`examples/basic/`](examples/basic/) | Scalars, `func`, UDTs, `seq[T]`, `seq[seq[T]]`, `VbaVariant` dispatch |
| [`examples/arrays/`](examples/arrays/) | Array ops: sum, mean, dot product, 2-D transforms |
| [`examples/ranges/`](examples/ranges/) | Excel range round-trips, statistics, and the worksheet result writer |

Each folder contains:
- `*.nim` — the Nim DLL source
- A generated `.bas` declaration module to import into Excel
- `*_Usage.bas` — hand-written VBA demo Subs you can run immediately

In 64-bit desktop Excel for Windows, import `Basic.bas` and `Basic_Movable.bas`
for the movable Basic demo. `RunExample` loads `NimBasic.dll` from the saved
workbook's folder and calls `nimvbaInit` on every run. It calls `nimvbaDeinit`
after each run and keeps using the DLL; that cleanup is safe because the
runtime stays up. On the **Example** sheet, C11 shows `7`, C12 shows the loaded
DLL path, and C13 shows `DLL call completed.` or an error. If **Example** is
missing or its result cells cannot be edited, a dialog explains how to fix them.
Closing the workbook or resetting VBA does not require quitting Excel. Quit
Excel only when the DLL is already loaded from another folder, or before moving
the loaded DLL.
[Movable Basic setup and checks](examples/basic/README.md)

The range example's `WriteResult` clears the anchor cell for scalar `Empty`.
A rank-two result with known bounds and zero rows raises Excel's native
`Resize` error before changing any cell. See the
[worksheet writer example](examples/ranges/README.md) for the Excel checks.

---

## Development

From a fresh checkout, use Nim 2.4.2 and Git. Sync the dependency checkout to
the commit in `atlas.lock`, then verify the compiler paths.

```sh
nim depsSync
nim depsCheck
```

`nim depsCheck` compares the Atlas section and recorded Nimble manifest with the
lock and checks that the configured compiler paths exist. Direct and transitive
requirements, including those of selected dependency features, must account for
the lock entries. Explicit 40-digit hexadecimal commit pins must match the lock.
URL requirements, including `gh:` and `gl:` aliases, must match the locked
repository and owner. The check skips line and block comments and reads
requirement lists across blank and comment lines. Use `nim depsStatus` to compare
the locked and checked-out revisions.

Run the native tests on Linux or Windows. Pass a test filename without the
extension to run it individually.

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

Put compiler options such as `-d:release` and `--cc:clang` before `test`. Nim
also accepts task spellings such as `Test`. Runner options follow the test
names; without a name, write them after the word `all`, as in `nim test all
--compile-only`. `nim test all` alone is `nim test`, and `nim asan` takes `all`
the same way. `all` is reserved: both tasks stop when `tests/all.nim`,
`tests/tall.nim` or either name under `tests/windows` exists. `nimble test` runs
the whole suite and takes no arguments; give test names and options to `nim
test`. The runner carries the build mode and compiler through to each test,
except `## Under Wine`, which always uses Zig. `nim asan` applies the caller's
`--flags` and then the task's required Clang AddressSanitizer flags. Both tasks
build the runner with a private executable and compiler cache. Each invocation
has private build and log directories. Every test compile and run, including
retries, gets a fresh temporary directory that the runner removes at the end and
when it dies from an unhandled exception. On Linux, when the runner or its
process group receives SIGTERM, SIGINT or SIGHUP (Ctrl-C and `timeout` signal
the group), it kills every running compile and test, removes these directories
and exits with status 128 + the signal. A signal sent only to the `nim test`
process is not forwarded to the runner, which runs on until its tests end. On
Windows a stop does none of this.

The runner discovers `tests/t*.nim` and `tests/windows/t*.nim`; a test name must
be unique across both. A file whose first comment lines include `## Under Wine` is
Windows-only. On Windows it is compiled and run natively. On Linux the runner
cross-compiles it as an x64 Windows program with the Zig flags `nim winRelease`
uses (`nim winFlags` prints them) before the build-mode flags and `--flags`,
and runs it with Wine, without a display, in a private prefix that each invocation
creates once and removes, after stopping its Wine server, at the end, on the stop
signals above, and when the runner dies from an unhandled exception. SIGKILL
cannot be handled: the Wine server, its processes and the prefix (about 0.7 GB)
then stay until removed by hand. The prefix is
`nim/nimvba-tests/run-*/tmp/wineprefix` under `$XDG_CACHE_HOME`, or under the
temporary directory when that is unset. This needs `zig`, `wine` and `wineserver` on
`PATH` (`--compile-only` needs only `zig`). Without them the test is reported as
`SKIP` with the missing tool, counted as skipped in the summary, and the exit
status does not change. `nim asan` skips these tests.

Use `--compile-only` to build the selected tests without running them. Omit the
names to build every test eligible on the platform and under the requested filters.
Use quotes inside `--flags` to keep spaces in a compiler argument. For example,
`nim test tcodegen --flags:'--path:"dir with space"'` passes one path argument.
When the runner retries a failed test, it saves the first failure as
`<name>.fail.log` and writes the retry to `<name>.log`. It exits with status 1 for
failures, including tests that pass on retry. A test stopped by the runner's
`--timeout` is reported as timed out. A program that returns status 124 is
reported as `exit 124`.

The tests cover:

- `ttypes`: Nim-to-VBA type mapping.
- `texports`: the `{.vbaExport.}` macro and VBA declaration building.
- `tcodegen`: VBA module generation.
- `tcell`: standalone worksheet cell values.
- `tinit`: repeated `nimvbaInit` and `nimvbaDeinit` calls.
- `tbasic_movable`: required lines in the movable Basic demo's VBA.
- `tdeps`: the dependency checker.
- `tformat`: the formatting of Nim files.
- `ttester`: the test runner.
- `ttesterwine`: the runner's `## Under Wine` tests.
- `trunnercli`: the `nim test`, `nim asan` and `nimble test` tasks.
- `tests/native/`: a C caller that checks the worksheet DLL's ABI.
- `tworksheet` (`tests/windows/`): the Windows worksheet value adapter and its
  failure paths, run under Wine on Linux.

Testing the DLL from Excel requires Windows.

```sh
nim fmt   # Format the library, tests, and tools with nimpretty on Linux
nim docs  # Build the API reference in htmldocs/
```

On Windows, build the basic example with
`nim c -d:dll -o:bin/NimBasic.dll examples/basic/basic.nim`. With Zig and Bash
on Linux, `nim winRelease` cross-compiles the same Windows x64 DLL.

---

## Project Layout

```
nimvba/
├── src/
│   ├── nimvba.nim            # main VBA interop module
│   └── nimvba/
│       ├── cell.nim           # standalone worksheet cell values
│       ├── worksheet.nim      # Windows x64 worksheet value adapter
│       ├── types.nim         # Nim→VBA type mapping
│       ├── variant.nim       # VbaVariant, seq pack/unpack helpers
│       ├── registry.nim      # compile-time declaration accumulator
│       ├── exports.nim       # {.vbaExport.} macro
│       ├── codegen.nim       # generateVbaModule template
│       └── init.nim          # nimvbaSetup template
├── tests/
│   ├── config.nims           # shared --path switch
│   ├── ttypes.nim            # type mapping
│   ├── texports.nim          # export macro and declarations
│   ├── tcodegen.nim          # VBA module generation
│   ├── tcell.nim             # worksheet cell values
│   ├── tinit.nim             # repeated init and deinit
│   ├── tbasic_movable.nim    # movable Basic demo's VBA
│   ├── tdeps.nim             # dependency checker
│   ├── tformat.nim           # Nim file formatting
│   ├── ttester.nim           # tests of the runner
│   ├── ttesterwine.nim       # runner tests under Wine
│   ├── trunnercli.nim        # test and asan tasks
│   ├── tester.nim            # test runner
│   ├── native/               # C check of the worksheet DLL ABI
│   └── windows/              # Windows worksheet adapter checks (Under Wine)
├── examples/
│   ├── basic/
│   ├── arrays/
│   └── ranges/
├── deps/                     # local dependency checkouts
├── atlas.lock                # locked development dependencies
├── nim.cfg                   # dependency paths
├── nimvba.nimble
├── config.nims
└── README.md
```

---

## How It Works

### The `{.vbaExport.}` Macro

For a proc with `seq[T]` parameters the macro:

1. **Rewrites each `seq[T]` parameter** to `param_raw: ptr VARIANT` in the
   exported signature.
2. **Injects** `let param = vbaUnpackSeq[T](param_raw)` so your body sees a
   normal `seq[T]`.
3. For `seq` **return types** generates a `_nimvba_impl` inner proc with your
   body, then an exported wrapper that packs the result via
   `vbaPackSeq[T]` / `vbaPackGrid[T]`.
4. Adds `{.exportc, dynlib, stdcall, raises: [].}` for the correct Windows DLL
   ABI and enforced exception safety.
5. Registers a `Declare PtrSafe` string for `generateVbaModule`.

Scalar-only procs are a simple pass-through — pragmas added, declaration
registered, body untouched.

### `generateVbaModule`

```nim
generateVbaModule("MyLib.bas", dllName = "MyLib.dll")
```

Pulls all registered declarations, wraps them in a VBA module header with
`Option Explicit`, and writes the file via `static: writeFile(…)` **during
compilation** — no separate post-build step.

---

## Dependencies

| Package | Purpose |
|---|---|
| [winim](https://github.com/khchen/winim) ≥ 3.9.0 | SAFEARRAY / COM Variant ABI, BSTR |

The development checkout uses the winim commit in `atlas.lock`. Nimble and
Atlas can also resolve winim when installing nimvba as a dependency.

---

## Limitations

- **Windows x64 only** for DLL execution.  Nim source compiles on Linux / macOS
  (useful for CI), but the DLL only loads on Windows.
- **No exception propagation** — exceptions must not cross the DLL boundary.
  The compiler enforces this via `{.raises: [].}` on every exported proc.
- **64-bit Office required** for `LongLong` parameters.

---

## Contributing

Pull requests are welcome. Please run `nim test` before submitting.

---

## License

MIT — see [LICENSE](LICENSE).
