# nimvba

> **Write idiomatic Nim. Call it from Excel.**

nimvba is a Nim library that eliminates the boilerplate of building Windows DLLs
callable from VBA/Excel.  A single pragma — `{.vbaExport.}` — handles the
C-ABI pragmas, SAFEARRAY marshalling, and `generateVbaModule` writes a
ready-to-import `.bas` file alongside your compiled DLL.

```
Excel  ←──────────────────────────────────────────────────────────→  Nim DLL
Cells  →  VBA reads range  →  calls DLL function  →  Nim crunches  →  result
```

Excel is slow for heavy computation.  VBA is faster but still interpreted.
Nim compiles to native machine code and is called directly from VBA via a
standard Windows `Declare PtrSafe` interface — **no COM, no add-in SDK needed**.

---

## Features

- **One pragma** — `{.vbaExport.}` marks any proc for DLL export.
- **Ergonomic arrays** — use `seq[T]` and `seq[seq[T]]` directly; the macro
  rewrites them to SAFEARRAY ABI automatically.  No `ptr UncheckedArray[T]` +
  count pairs, no manual marshalling.
- **Excel range round-trips** — pass a worksheet range as `seq[seq[float64]]`,
  process it in Nim, return the modified grid.  VBA writes it straight back to
  a range.
- **Variant support** — `VbaVariant` gives you full COM Variant flexibility when
  you need it.  `seq[T]` / `seq[seq[T]]` are the ergonomic shorthand.
- **Auto VBA declarations** — `generateVbaModule("MyLib.bas")` writes the
  complete VBA module at *compile time*.  No manual `Declare` lines to maintain.
- **Type-safe mapping** — scalars, strings, structs, arrays all covered.
- **Zero runtime overhead** — pure compile-time code generation; no wrapper DLL.
- **Powered by winim** — SAFEARRAY / COM lifetime management handled by
  [winim](https://github.com/khchen/winim).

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
import std/math

setVbaDllName("MyLib.dll")   # name embedded in every Declare statement
nimvbaSetup()                # inserts nimvbaInit / nimvbaDeinit exports

# --- Scalars ---
proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  a + b

# --- 1-D array → scalar ---
proc nimMean*(data: seq[float64]): float64 {.vbaExport.} =
  for x in data: result += x
  result / float64(data.len)

# --- 1-D array → 1-D array ---
proc nimNormalize*(data: seq[float64]): seq[float64] {.vbaExport.} =
  let mean = nimMean(data)
  data.mapIt(it - mean)

# --- Excel range round-trip (2-D) ---
proc nimDoubleRange*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  result = grid
  for row in result.mitems:
    for cell in row.mitems: cell *= 2.0

generateVbaModule("MyLib.bas")   # written during compilation
```

### 2 — Compile

```bat
nim c --app:lib --noMain --gc:orc -d:release -o:MyLib.dll mylib.nim
```

The compiler writes `MyLib.bas` alongside the DLL.

### 3 — Import into Excel

1. Open the VBA IDE (`Alt-F11`).
2. `File → Import File…` → select `MyLib.bas`.
3. Copy `MyLib.dll` into the **same folder** as your workbook.

### 4 — Call from VBA

```vba
Private Sub Workbook_Open()
    nimvbaInit          ' initialise the Nim runtime once
End Sub

Sub Demo()
    ' Scalar call
    Debug.Print nimAdd(3, 4)      ' → 7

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

Use `seq[seq[T]]` for a worksheet range.  VBA's `Range.Value` property returns
a 2-D Variant array which is unpacked automatically.

```nim
proc nimZScore*(grid: seq[seq[float64]]): seq[seq[float64]] {.vbaExport.} =
  # normalise each column to zero mean / unit variance
  ...
```

```vba
Dim data As Variant : data = Range("A1:F50").Value
Range("H1:M50").Value = nimZScore(data)
```

### Raw Variant — `VbaVariant`

When you need full COM Variant flexibility (mixed types, error values, IDispatch),
use `VbaVariant` and the helper procs:

```nim
proc nimEcho*(v: VbaVariant): VbaVariant {.vbaExport.} =
  if v.isArray:
    result = toVbaVariant(v.asSeq[float64])
  else:
    result = toVbaVariant(v.asFloat64 * 2.0)
```

| Helper | Description |
|---|---|
| `v.asInt32` | Extract `Long` |
| `v.asFloat64` | Extract `Double` |
| `v.asBool` | Extract `Boolean` |
| `v.asString` | Extract `String` |
| `v.asSeq[T]` | Extract 1-D SAFEARRAY as `seq[T]` |
| `v.asGrid[T]` | Extract 2-D SAFEARRAY as `seq[seq[T]]` |
| `v.isArray` | `true` when the Variant wraps a SAFEARRAY |
| `toVbaVariant(x)` | Wrap scalar/seq/grid into `VbaVariant` |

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
  import std/math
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
| `nimvbaInit` | Once, before any other Nim function (e.g. `Workbook_Open`) |
| `nimvbaDeinit` | When the workbook closes (`Workbook_BeforeClose`) |

```vba
Private Sub Workbook_Open()
    nimvbaInit
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    nimvbaDeinit
End Sub
```

---

## Building for Release

```bat
nim c ^
  --app:lib ^
  --noMain ^
  --gc:orc ^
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
  switch("gc", "orc")
  switch("define", "release")
```

Then: `nim c -d:dll -o:MyLib.dll mylib.nim`

---

## Examples

| Example | Description |
|---|---|
| [`examples/basic/`](examples/basic/) | Scalars, strings, UDTs, `seq[T]`, `seq[seq[T]]`, `VbaVariant` |
| [`examples/arrays/`](examples/arrays/) | Array ops: sum, mean, stddev, dot product, 2-D column sums |
| [`examples/ranges/`](examples/ranges/) | Excel range round-trips: column means, z-score normalisation, row normalisation |

Each folder contains a `.nim` source and the auto-generated `.bas` VBA module.

---

## Project Layout

```
nimvba/
├── src/
│   ├── nimvba.nim            # main module (re-exports everything)
│   └── nimvba/
│       ├── types.nim         # Nim→VBA type mapping
│       ├── variant.nim       # VbaVariant, seq pack/unpack helpers (winim)
│       ├── registry.nim      # compile-time declaration accumulator
│       ├── exports.nim       # {.vbaExport.} macro
│       ├── codegen.nim       # generateVbaModule macro
│       └── init.nim          # nimvbaSetup template
├── tests/
│   ├── test_types.nim
│   ├── test_exports.nim
│   └── test_codegen.nim
├── examples/
│   ├── basic/   (basic.nim, Basic.bas)
│   ├── arrays/  (arrays.nim, Arrays.bas)
│   └── ranges/  (ranges.nim, Ranges.bas)
├── deps/                     # atlas-managed dependencies (winim etc.)
├── nimvba.nimble
├── config.nims
└── README.md
```

---

## Running the Tests

```sh
nimble test
```

Tests cover type mapping, macro output correctness, and VBA module generation.
DLL load/call tests require a Windows environment.

---

## How It Works

### The `{.vbaExport.}` Macro

For a proc with `seq[T]` parameters the macro:

1. **Rewrites each `seq[T]` parameter** to `param_raw: ptr VARIANT` in the
   exported proc signature.
2. **Injects** `let param = vbaUnpackSeq[T](param_raw)` so your body sees a
   normal `seq[T]`.
3. For `seq` **return types** generates a `_nimvba_impl` inner proc with your
   body, then an exported wrapper that calls it and packs the result via
   `vbaPackSeq[T]` / `vbaPackGrid[T]`.
4. Adds `{.exportc, dynlib, stdcall.}` for the correct Windows DLL ABI.
5. Registers a `Declare PtrSafe` string for `generateVbaModule`.

For scalar-only procs the macro is a simple pass-through — adds export pragmas
and registers the declaration.

### `generateVbaModule`

```nim
generateVbaModule("MyLib.bas", dllName = "MyLib.dll")
```

Pulls all registered declarations, wraps them in a VBA module header with
`Option Explicit`, and emits a `static: writeFile(…)` block so the `.bas` file
is written **during compilation** — no separate post-build step.

---

## Dependencies

| Package | Purpose |
|---|---|
| [winim](https://github.com/khchen/winim) ≥ 3.9.0 | SAFEARRAY / COM Variant ABI, BSTR |

winim is managed automatically by atlas or nimble.

---

## Limitations

- **Windows x64 only** for DLL execution.  Nim source can be compiled on
  Linux / macOS (useful for CI), but the DLL only loads on Windows.
- **No exception propagation** — Nim exceptions must not cross the DLL boundary.
  Wrap exception-raising code in `try/except` before returning.
- **64-bit Office required** for `LongLong` parameters.

---

## Contributing

Pull requests are welcome.  Please run `nimble test` before submitting.

---

## License

MIT — see [LICENSE](LICENSE).
