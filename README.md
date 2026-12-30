# nimvba

[![CI](https://github.com/xrfez/nimvba/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/xrfez/nimvba/actions/workflows/ci.yml)

Current release: 2.1.0 ([releases](https://github.com/xrfez/nimvba/releases)). CI builds and tests it on Linux and Windows.

Write a function in [Nim](https://nim-lang.org/) and use it in Excel, as a cell formula or from
VBA. You mark a proc with one pragma, and the build writes the VBA module for you.

[All documentation, by goal](docs/index.md)

## At a glance

Nim:

```nim
import nimvba

proc toCelsius*(f: float64): float64 {.vbaFormula.} =
  (f - 32) * 5 / 9
```

In a cell, `=toCelsius(212)` gives `100`. In VBA, this prints `100`:

```vba
Sub ShowCelsius()
    Debug.Print toCelsius(212)
End Sub
```

## What you get

- **The VBA is written for you.** Building the DLL writes a module with a VBA function or sub
  for each export. You import it and write no `Declare`.
- **One DLL beside the workbook.** The person who gets both has nothing to install or register.
- **Faster where the work is heavy.** The median of each row of 20,000 x 96 numbers took
  0.15 s in the DLL, with Nim's own sort, and 2.4 s in a VBA loop with an insertion sort.
  Multiplying each number by 3 was about 3 times faster. Reading and writing cells takes as
  long as before ([measured in Excel](docs/limits.md#is-it-the-right-tool)).
- **Nim values in your proc.** Numbers and text, ranges as `seq`, dates as serial numbers,
  and worksheet errors and mixed cells as `Cell`.
- **A Nim exception becomes a VBA error.** VBA gets its message, Excel stays open and the next
  call works ([what nobody can catch](docs/limits.md#what-nobody-can-catch)).
- **A module that does not fit its DLL says so.** Where a signature changed, the call raises
  error 20002 and names the function, in place of crashing. A change to a body alone is not seen.
- **More than Excel.** Also Word, Access, PowerPoint and classic Outlook, with
  [one build option](docs/guide/hosts.md).
- **Tested without Excel.** An export stays an ordinary Nim proc that your Nim tests can call.
  `nimvbacheck` calls the built DLL and compares the module with it, so
  [CI can do both](docs/guide/check-dll.md), on Windows or under Wine.

## What it costs

It needs 64-bit Office for Windows. A VBA call runs on Excel's main thread, and Excel waits
until it returns. See [Is it the right tool?](docs/limits.md#is-it-the-right-tool)

## Install

nimvba is not on the Nim package list: install it from its repository address. You need:

- Nim 2.2 or newer that builds and runs a program
  ([the check](docs/guide/getting-started.md#what-you-need)). The contributor image has
  Nim 2.4.4, the version nimvba is tested with.
- [Git](https://git-scm.com/).
- On Linux also [Zig](https://ziglang.org/), with `zig` on `PATH`.

A [dev container](contrib/devcontainer/README.md) has these installed.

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

## Your first function

1. Save the Nim code [above](#at-a-glance) as `temperature.nim`.
2. Build the DLL. On Linux, first add the
   [`config.nims`](docs/guide/getting-started.md#on-linux) beside it.

   ```sh
   nim c --app:lib -d:release -o:Temperature.dll temperature.nim
   ```

   On Linux, copy `Temperature.dll` and `Temperature.bas` to the Windows computer.

3. Put `Temperature.dll` beside a workbook saved as `.xlsm`. In the VBA editor (`Alt-F11`),
   import `Temperature.bas`. Type `=toCelsius(212)` in a cell: it shows `100`.

If it does not, run `?Temperature_SelfCheck` in the Immediate window (`Ctrl-G`).

## When a call fails

VBA gets a run-time error, and a cell shows `#VALUE!`.

| Number | What happened |
|---|---|
| 20001 | The module could not find, load or release the DLL. |
| 20002 | The module and the DLL do not match. |
| 20003 | The call failed: your proc raised, a value was refused, or a VBA-only function was used in a cell. |

A call of a library function clears `Err`, so read `Err` before the next call.
[What to do for each](docs/limits.md#error-numbers).

## Next

- [Getting started](docs/guide/getting-started.md): from an empty folder to a working function.
- [Passing values](docs/guide/pass-values.md): text, ranges, dates and optional arguments.
- [Worksheet cells](docs/guide/worksheet.md): which pragma, and results over a range.
- [Write-back](docs/guide/write-back.md): change a VBA variable from Nim.
- [Find a fault](docs/guide/check-dll.md): check a DLL without Excel.
- [Release](docs/guide/release.md): give the workbook to someone.
- [Other Office programs](docs/guide/hosts.md): Word, Access, PowerPoint and Outlook.
- [The example](examples/mylib/README.md) (`examples/mylib`): one proc of each form.
- [Nim API](docs/api.md) and [limits](docs/limits.md).

## Build and test

In a clone, run `nim depsSync`, then `nim test`
before a pull request ([more](docs/architecture.md#build-and-test)). Pull requests are welcome.

## License

MIT: see [LICENSE](LICENSE).
