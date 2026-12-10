# nimvba: architecture

nimvba turns Nim procedures into Windows DLL exports and generates the VBA declarations
needed to call them.

## Modules
- `src/nimvba.nim`: re-exports the VBA interop modules.
- `src/nimvba/cell.nim`: standalone `nimvba/cell` import for owned worksheet values.
- `src/nimvba/types.nim`: parameter kinds and registry types.
- `src/nimvba/variant.nim`: `VbaVariant`, `VbaString`, pack/unpack, `VbaVarKind`.
- `src/nimvba/exports.nim`: the `{.vbaExport.}` macro (ABI wrappers).
- `src/nimvba/registry.nim`: compile-time VBA `Declare` lines and `setVbaDllName`.
- `src/nimvba/codegen.nim`: `generateVbaModule`, writes the `.bas` file.
- `src/nimvba/init.nim`: `nimvbaSetup`, which emits the DLL's VBA lifecycle exports. Only the
  first `nimvbaInit` runs `NimMain`, so a repeat call keeps the library's state. The movable
  Basic demo calls `nimvbaDeinit` after every run and keeps using the DLL; that is safe
  because the runtime stays up.

Mixed Nim callbacks can take and return `Cell` by value. The `kind` discriminant
selects Empty, a `float64` number, a Boolean, a Nim string, or a signed 32-bit
worksheet error code. Strings retain their bytes, and errors retain their codes.
`Cell` is independent of `VbaVariant` and numeric-only worksheet coercion.

On Windows x64, `mapWorksheetCells` in `nimvba/worksheet` accepts a borrowed `ptr VARIANT`.
It decodes each supported scalar tag into a `Cell`, calls the transform, and writes the
returned cell to independently owned storage. Text conversion uses explicit UTF-16 and
UTF-8 lengths. For rank-two Variant SAFEARRAYs, the adapter checks the element type, size
and extents, then traverses locked source and destination data in the same storage order.
The result starts at (1, 1) regardless of the source bounds. An unsupported tag or failed
conversion clears partial output and returns `VT_ERROR` with SCODE `0x800A07DF`.

## Build and test

`config.nims` adds the library's source directory and selects ORC. `nim.cfg` contains the
dependency paths from `atlas.lock`, which pins winim for checkout builds.
`nim depsCheck` verifies configuration agreement and compiler path existence.
It requires the exact project manifest recorded in the lock and reports missing
or unused lock entries. It follows direct and transitive Nimble requirements
and feature blocks explicitly selected on dependencies. A full commit pin must
match the locked commit. URL requirements and supported forge aliases match by
repository URL, including the owner. Line and block comments are skipped, and
blank or comment-only lines can appear inside multiline requirement lists.
`nim depsStatus` reports the locked and checked-out revisions. In a fresh clone,
`nim depsSync` fetches the missing checkout at the locked revision.

`nim test` and `nim asan` build the runner in a private directory with its own
compiler cache. They forward compiler options that precede the task name and
follow Nim's convention of ignoring case and underscores in task names. Use
`nim test --` or `nim asan --` to pass runner options without naming a test.
`tests/tester.nim` builds each test separately using the runner's build mode and C
compiler, except a file marked `## Under Wine`, which is always cross-compiled with
Zig. The ASan task adds required Clang sanitizer flags after the caller's
`--flags` in each test compilation. Each invocation has private
binaries, compiler caches, and logs. Each compilation and execution gets a fresh
temporary directory through `TMPDIR`, `TMP`, and `TEMP` (Wine runs share one `TMPDIR`,
through which Wine finds its server). This isolates the declaration
registry during parallel compilation and files written during each retry. The
runner removes these temporary directories at the end of the invocation and when
it dies from an unhandled exception. On Linux, when the runner or its process
group receives SIGTERM, SIGINT or SIGHUP, it also kills every running compile and
test (each leads its own process group), removes them and exits with status
128 + the signal. A signal sent only to the outer `nim test` process is not
forwarded to the runner.
On Windows a stop does none of this.
With `--compile-only`, the runner builds the same selection it would normally
run and skips execution.
Quoted spans in `--flags` keep spaces inside compiler arguments and preserve
backslashes in Windows paths. Before retrying a failure, the runner saves its
output in `<name>.fail.log` and reports it alongside the retry result.
Timeouts are recorded when the runner terminates a process. Programs that
return status 124 are reported with that exit code.
The runner returns status 1 for failures and flaky tests.

The runner discovers `tests/t*.nim` and `tests/windows/t*.nim`. A file marked
`## Under Wine` is Windows-only: on Windows it is compiled and run natively; on
Linux it is cross-compiled for x64 Windows with the Zig flags of `nim winRelease`
(printed by `nim winFlags`; those flags precede the build-mode flags) and run with
Wine, headless, in a private prefix that each invocation creates once and removes,
after stopping its Wine server, at the end, on the stop signals above, and when
the runner dies from an unhandled exception. After SIGKILL the Wine server, its
processes and the prefix (about 0.7 GB) stay until removed by hand; the prefix is
`nim/nimvba-tests/run-*/tmp/wineprefix` under `$XDG_CACHE_HOME`, or under the
temporary directory when that is unset. Without `zig`, `wine`
or `wineserver` on `PATH` the
test is reported as skipped and the exit status does not change.

The tests it discovers cover type mapping (`ttypes`), export declarations
(`texports`), VBA module generation (`tcodegen`), worksheet cell values (`tcell`),
repeated initialisation and deinitialisation (`tinit`), the movable Basic demo's
VBA (`tbasic_movable`), the dependency checker (`tdeps`), Nim file formatting
(`tformat`), the test runner (`ttester`, and `ttesterwine` for Wine tests), the
`nim test` and `nim asan` tasks (`trunnercli`) and, under Wine, the Windows
worksheet adapter (`tworksheet` in `tests/windows/`). Outside that discovery,
`tests/native/` checks the worksheet DLL's ABI from C.

`nim docs` builds the VBA interop API reference from the source comments.
`nim doc src/nimvba/cell.nim` builds the standalone `Cell` reference. See the
[README](../README.md#development) for checkout setup and commands.
