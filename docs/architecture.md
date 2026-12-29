# nimvba: architecture

nimvba turns Nim procedures into Windows DLL exports and generates the VBA module that
calls them.

## Modules
- `src/nimvba.nim`: the public module. It re-exports `vbaExport`, `vbaFormula`, `vbaMap` and `Cell` with
  its kinds, constructors and `toNumber`. The other modules are imported by the macros, which
  name their symbols in the generated code, and are not re-exported. `examples/mylib/` is an
  author's module that uses it.
- `src/nimvba/cell.nim`: standalone `nimvba/cell` import for owned worksheet values
  and `toNumber`.
- `src/nimvba/marshal.nim`: borrowed reads, fresh results, and write-back into a
  caller's Variant. Internal to the library, not an API for users. Not re-exported.
- `src/nimvba/types.nim`: `ExportTypes`, the closed list of types an export takes and
  returns; the `{.vbaExport.}` check and its error message both read it.
- `src/nimvba/exports.nim`: the `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}` macros.
  The first two have one body: a
  `vbaFormula` function may be used in a worksheet cell, and the generated function of a
  `vbaExport` one refuses a cell before it calls the DLL. It is a typed macro: the compiler
  resolves each parameter and result type first, so an alias or a `distinct` type is followed
  to its base before the check against `ExportTypes`. A refusal is a compile error at the
  proc's line naming the parameter, its type and the supported list. The proc stays as
  written; on Windows the macro adds a stub `<name>_<hash8>` with the one export shape
  `int32 __stdcall (<arguments>, VARIANT *result)`: numbers by value, `bool` as `int32`,
  text as a pointer to a BSTR's UTF-16 data, a list, table or `Cell` as a pointer to the
  caller's Variant, read with marshal.nim's `read` (an argument error names the parameter
  before marshal.nim's `row R, column C holds ...`). Status 0 leaves the value in `result`.
  Status 1 is an argument that could not be used: invalid UTF-16 text, a cell of the wrong
  kind (`<proc>: <parameter>: row R, column C holds ...`), or a shape the parameter cannot
  take. Status 2 is the proc raising an ordinary error, or a result or write-back that could
  not be delivered (a ragged table, a whole number too large for a cell, invalid UTF-8 text,
  a typed VBA array that cannot hold the new value). Status 3 is a bug Nim detected. On
  failure `result` holds `<proc>: <message>`. Building a DLL (`--app:lib`) is a
  compile error at the exported proc in two cases. A Defect could not reach the stub (`--panics:on`,
  `-d:nimPanics`, `--exceptions:quirky`): the switches are global, so the macro tests
  them itself. Or `overflowChecks`, `boundChecks`, `rangeChecks`, `objChecks`,
  `fieldChecks` or `assertions` is off at that proc: the macro emits a
  `when not compileOption(...)` with `{.error.}` beside the stub, so the compiler
  evaluates it where the proc is and sees a switch, a config file and a `{.push.}` above
  the proc alike. `-d:release` keeps all six. What the proc calls and a push inside its
  body are not looked at; a nil dereference, a stack overflow and `quit()` have no check.
- `src/nimvba/abi.nim`: the stubs' run-time side on Windows: starting the runtime on the
  first call (static C data; an interlocked compare-and-swap so one caller runs NimMain
  and a second thread's first call waits until it has returned; a thread-local flag set
  around NimMain). Built with `--noMain`, a call that the starting thread itself makes while the library
  is starting (top-level code that calls back into the DLL) returns status 3 with the text
  `<proc>: called while the library is starting`; a second thread calling meanwhile waits
  for the start and then runs normally. Built without `--noMain`, Windows starts the runtime
  when the DLL is loaded and such a call runs normally. This module's own initialisation claims the started state if it is still
  idle, so NimMain runs once whether a stub ran it or, in a build without `--noMain`,
  the `DllMain` Nim emits. Calls come from the host's one thread (VBA); a call from
  another thread is not supported beyond not corrupting the start. Also the raw
  VARIANT writes of scalar results and messages; text goes through marshal.nim's
  `decodeUtf16` and `toBstr`, the library's one UTF-16/UTF-8 conversion (strict, the same
  on every platform; `toBstr` is lenient only for a failure message).
  `toBstr` counts UTF-16 units before requesting one BSTR of that length. In strict mode,
  malformed UTF-8 fails before allocation. The writer counts leading ASCII bytes directly
  and widens them in the write pass.
- `src/nimvba/selfcheck.nim`: the fixed values of the self-check, each with its VBA type,
  listed only here.
- `src/nimvba/builtins.nim`: the three exports every DLL carries for its self-check, with
  fixed names and the one stub shape: `nimvba_about(result)` gives `built <date> <time>,
  nimvba <version>, Nim <version>, <debug|release>`, and `nimvba_echo(value, result)` an
  exact copy of `value` in its shape (marshal.nim's `mapCells` with a proc returning its
  cell), and `nimvba_selfcheck(probe, result)` compares each element of the array `probe`
  with selfcheck.nim's list, type and value, reading it with marshal.nim's `read`, and gives
  `ok, nimvba <version>` or one line naming the first difference. They are compiled with
  this module, so once per DLL however many modules export, and are not in the export list
  or the manifest.
- `src/nimvba/registry.nim`: the one compile-time list of exports (`vbaExports`): name,
  symbol `<name>_<hash8>` (FNV-1a of the resolved signature: form, name, each parameter's
  name, resolved type, shape, write-back and default, and the result's type and shape),
  doc comment, parameters with their Nim and VBA types, result, and whether a cell may use
  it (the symbol does not cover that: the stub is the same). The
  compiler holds it for the whole compilation, so exports of every module are in it, and
  nothing is written to disk while it fills.
- `src/nimvba/codegen.nim`: `renderBas`, a pure function giving the whole VBA module of a
  DLL from the export list: private `Declare`s, one public `Function` or `Sub` per export,
  `<Name>_SelfCheck` (its array rendered from selfcheck.nim's list by `selfCheckLines`),
  `<Name>_Put`, `<Name>_Unload` and their private helpers, ASCII with CRLF line ends.
  A custom `HostSpec` is refused before rendering unless `program` and `fileNoun` are
  nonempty printable ASCII without double quotes, and `folderExpr` is nonempty printable
  ASCII. `folderExpr` is a VBA expression, not a string literal, so it may contain quotes.
  A nonempty `locationAdvice` follows the `program` rule. The host overload applies that
  rule to each built-in spec. Generated locals use the `nvl_` prefix,
  which an export or a parameter cannot start with, so a local cannot hide a Declare or
  another name in the module. Declares, helpers and the real procedures are under
  `#If Win64`; the `#Else` is the same public names as `Variant` stubs that only raise
  20001, so 32-bit Excel compiles. `Bind` records the module handle of the bare DLL
  name, loads the workbook's DLL, and raises 20001 when that handle was already a
  different module. Handles are compared; paths are not. A path of 260 characters or
  more, beside the workbook or under a OneDrive folder, raises 20001 with its length
  and is not skipped for a shorter candidate.
  A wrapper, a cell function's helper and `<Name>_SelfCheck` put only the Declare call
  under an error handler. Error 453 marks the module not ready and runs `Bind` again,
  then repeats that call once; Excel looks the entry point up again and does not call a
  stale address, so the retry is safe. A second 453 raises 20001; any other error is
  re-raised with its number, source and description, and the library's own errors stay
  outside the handler.
  Each `On Error Resume Next` clears `Err` before the probed statement and reads only that
  result. The caller's `Err` is not saved or restored.
  `renderManifest` gives the JSON manifest
  of the same list. In a library build the macro writes both beside the output file, named
  after it, whole, once per export; the output folder is made with the host's shell, since
  the compiler creates it only when it links. A POSIX host probes each output file the
  same way before writing it, and a failure names the path and the shell's reason. A
  Windows host keeps the directory check; a failure there is still the compiler's stack
  trace.
- `src/nimvba/excelnames.nim`: the names of Excel's own worksheet functions, which
  `{.vbaFormula.}` and `{.vbaMap.}` refuse; updated by hand from Microsoft's list. The same
  check refuses a proc named `r`, `c` or `rc` in any letter case under those two pragmas, and
  one named as any of 103 Excel 4.0 macro functions (`step`, `run`, `error`, ...), which Excel
  refuses in a cell formula; that list is the second one in the module, copied from what
  desktop Excel refused in December 2026.
- `src/nimvba/hosts.nim` supplies the module header and DLL folder lookup. The build
  define `nimvbaHost` and the manifest use these host values. Excel is the default
  and supplies worksheet adaptations.

  | Host | `program` | `fileNoun` | `HostSpec.folderExpr` | `locationAdvice` | `canHaveWebPath` | `worksheet` | `fixedFile` | `suppliedFolder` |
  | --- | --- | --- | --- | --- | --- | --- | --- | --- |
  | `excel` | `Excel` | `workbook` | `ThisWorkbook.Path` | `""` | true | true | false | false |
  | `word` | `Word` | `document or template` | `MacroContainer.Path` | `""` | true | false | false | false |
  | `access` | `Access` | `database` | `CodeProject.Path` | `use the local database folder` | false | false | false | false |
  | `powerpoint` | `PowerPoint` | `active presentation` | `ActivePresentation.Path` | `save the active presentation beside it in a local folder` | true | false | false | false |
  | `outlook` | `Outlook` | `VbaProject.otm` | `Environ$("APPDATA") & "\Microsoft\Outlook"` | `put it beside VbaProject.otm in the local Outlook profile folder` | false | false | true | false |
  | `other` | `this program` | `specified folder` | `nvs_folder` | `""` | false | false | false | true |

  `canHaveWebPath` enables OneDrive lookup. An empty `locationAdvice` uses save advice
  for Excel and Word, unless `suppliedFolder` takes precedence:
  "save this " followed by the file noun and " beside it in a local folder". The miss
  text uses "an" before a file noun that starts with a vowel, so
  PowerPoint reads "an active presentation". Outlook uses the folder beside the fixed
  `VbaProject.otm` file. `fixedFile`, not the file noun, selects the advice about
  shorter module names and redirected or roaming `APPDATA` for DLL paths of 260
  characters or more, and the advice to restart Outlook on a second error 453.

  With `other` (unproven outside Word), the author calls `<Name>_Use "<folder>"` once
  to set the local or UNC folder that `Bind` checks. `<Name>_Use` removes one trailing
  backslash before storing or comparing the folder, except at a drive root such as
  `C:\`. `Bind` adds a backslash only when needed. `<Name>_Unload` keeps that folder
  and allows `<Name>_Use` to change it.
- `src/nimvba/vbanames.nim`: which names the module can hold. In a library build
  `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}` refuse, at the proc's line, a DLL name
  that is not a VBA module name (including `ThisWorkbook`, `MacroContainer`, `CodeProject`,
  `ActivePresentation` and `Environ` from the folder lookups) and an export or parameter that is a VBA keyword, a cell
  reference (`XFD1048576` is the last cell; `XFE1` and `A1048577` are not), a name the
  module generates or uses (among them `Mid`, which its code calls) or one VBA reads as equal
  to another. The error names the pragma used. A parameter may still be `left`: that name is
  refused only as an export.
  The keywords are the words Excel for Microsoft 365 (64-bit) rejected as a variable,
  parameter and procedure name in December 2026, plus every name beginning `VB_`.

Mixed Nim callbacks can take and return `Cell` by value. The `kind` discriminant
selects Empty, a `float64` number, a Boolean, a Nim string, or a signed 32-bit
worksheet error code. Strings retain their bytes, and errors retain their codes. `toNumber` is the value a cell contributes
to worksheet arithmetic: a finite number unchanged, Empty as 0, a Boolean as 1
or 0, and text only when it is a plain decimal number: an optional sign, digits
with an optional decimal point, an optional exponent, and spaces around it. Any
other text ("1,000", "$5", "50%", "1/2/2020", "1_000", "0x10", "inf") and text
too large for a cell raise `ValueError`. A value too small to be a float64
rounds to 0. A number that is not finite and an error cell also raise
`ValueError`.

`withBorrow(src, view): body` in `nimvba/marshal` takes the `ptr VARIANT` VBA
passes. It follows a by-reference Variant, scalar or array, accepts a scalar or
a one- or two-dimensional SAFEARRAY, and keeps that array locked while `body`
runs. Copying, moving or returning the view is a compile error; `addr`, `swap`,
a `{.cursor.}` variable and a closure are not prevented and leave a dangling
view. The array is unlocked in every case. It does not copy, clear or write the caller's value. An object, an unknown tag
or more than two dimensions raises `MarshalError`. `cellAt`, `numberAt`,
`textAt` and `boolAt` read one zero-based cell. `numberAt` is strict: Empty,
text, a Boolean, an error, Null, a Decimal and a missing optional argument
fail, naming a cell or, for a scalar, "the value". Dates and currency are
numbers. `cellAt` refuses Null, a Decimal, an object and a missing argument
with "expected a number, text, a Boolean, an error or Empty". `read[T](src)` is the one door a stub uses: it borrows, reads and
unlocks, including when the read is rejected. `read[T](view)` builds a scalar, a
`seq[T]` or a `seq[seq[T]]` from that view without copying the input beyond the
result. A dynamic array that was never dimensioned reads as an empty `seq` or a
table of zero rows. An empty one-dimensional array read as a table also has
zero rows. A 1 x 1 array reads as one value. A scalar names itself "the value",
not a cell. A missing optional
argument passed whole fails with "the argument is missing". An `int64` or `int` target
refuses a Double beyond 2^53 as too large to convert exactly. `write[T]` stores
a scalar, a `seq[T]` or a `seq[seq[T]]` into an empty result Variant. A scalar
uses its own VARTYPE: `bool` is `VT_BOOL` (-1 or 0),
`int64` and `int` are `VT_I8`, and text is a fresh BSTR from UTF-8. A sequence is a fresh
1-based SAFEARRAY. Number elements are `VT_R8`. `bool`, `string` and `Cell`
elements are `VT_VARIANT`. A `seq` is one-dimensional. A `seq` of sequences is
two-dimensional. A ragged table is an error naming the first row whose length
differs. Zero rows are a zero-row array, not Empty. Rows that are all empty
are rows by zero columns. An `int64` or `int` a double cannot hold exactly is an error
naming the cell. Embedded NUL bytes are kept. Invalid UTF-8 is an error. A
`Cell` keeps Empty and the error code exact. A failed write frees any BSTR or
array it made and leaves the Variant as it arrived. `replace` writes a caller's
Variant back. It builds the replacement completely, and only then moves the new
one in and frees the old value. A failure before that swap leaves the
caller's Variant, array pointer and bytes unchanged. A plain Variant, direct
or by reference, takes any new value, whatever array or value it holds. A typed
VBA array (`Dim a() As Double`, passed as `VT_BYREF or VT_ARRAY or <type>`) is
replaced only when the new value is an array of the same element type;
otherwise the error says to declare the variable `As Variant`. A typed array
that was never dimensioned takes an array of its own element type. An array
VBA frees itself (`FADF_FIXEDSIZE`, `FADF_STATIC`, `FADF_EMBEDDED` or
`FADF_AUTO`, as from `Dim a(1 To 3) As Double`) is refused untouched on both
paths: "a fixed-size array cannot be replaced; declare it without bounds or As
Variant". A locked array is an error and is not freed. `replace` runs after
the `withBorrow` block of the same argument has ended: the stub reads a copy
inside the block, runs the proc, then replaces. Inside the block the array is
still locked, and `replace` refuses it with a message saying so.
`mapCells` and `mapNumbers` are the per-cell path of `{.vbaMap.}`: they borrow the
input, call the proc once per cell in storage order and write a fresh scalar or
1-based array of Variants of the same shape. `mapNumbers` passes a finite Double in a
Variant slot directly to the proc and uses `toNumber` for other numeric inputs. It
passes an error through, writes `#VALUE!` for a cell that cannot be used as a number
and writes `#NUM!` for a non-finite result. A raise in the proc propagates
with the cell's place put in front of its message; a cell that cannot be read raises
`MarshalError`, a result cell that cannot be written, or a result Windows cannot
allocate, lock or unlock, `ValueError`. `replace` is
`prepare` (build the replacement and check the caller's Variant can take it,
changing nothing) followed by `commit` (move the new one in; the old value is freed
when the replacement is destroyed, after every commit of the call).
A stub with several write-back parameters prepares each before the first commit,
so a refusal of any leaves every caller variable as it was (D42). When the same VBA
variable is passed for two write-back parameters, the last one written wins.

When a Windows call fails: every OleAut call of marshal.nim and abi.nim
(`SysAllocStringLen`, `SafeArrayCreate`, `SafeArrayAccessData`,
`SafeArrayUnaccessData`, `SafeArrayDestroy`, `VariantClear` and the `SafeArrayGet*`
readers) can fail in a real process. A failure while an argument is read is status 1, and
one while the result or a write-back is built, locked or unlocked is status 2, with
`<proc>: ` and the message in `result`, which is left Empty when the message itself
cannot be allocated. The caller's arguments, `var` ones included, keep every byte, their
arrays and the text inside, and every BSTR and array made for the call is freed exactly
once. A failed unlock fails the call unless it has already failed; the first message
stands. Only a refused free has nothing safe left to do, and the value is leaked: a
half-built result, a dropped write-back or a result the stub clears to report a later
failure leaks and the call fails as it would have; a `var` argument's old value whose free
is refused after every write-back is in leaks and the call succeeds; clearing the Empty
output before a scalar is written loses nothing, so its failure is ignored. `tmarshal_fail`
makes each call fail on each use a stub makes of it, through a seam compiled only into
tests: built with `-d:nimvbaFaults`, marshal.nim and abi.nim include `nimvba/faultcalls`,
whose procs take those calls' names and fail the use `nimvba/faults`' `failOn` chose.
Without the define the calls are winim's own and the DLL is the same.

## The checker
`tools/nimvbacheck.nim` checks a built DLL without Excel; it is a 64-bit Windows program and
uses only winim's raw `inc` API. `tools/nimvbacheck/pe.nim` reads the PE headers (MZ, PE
signature, machine 0x8664, PE32+ magic, IMAGE_FILE_DLL) before any load;
`tools/nimvbacheck/manifest.nim` reads `<Name>.json` and maps each parameter's VBA type to
the kind of argument the stub takes. The DLL is loaded with `LoadLibraryExW` and each
manifest symbol looked up with `GetProcAddress`. `call` reaches a stub from its address
alone: `tools/nimvbacheck/variantjson.nim` turns the JSON arguments into VARIANTs (an omitted
argument is the parameter's VBA literal `default`; integers stored sign-extended in the 8
bytes `DispCallFunc` copies, `bool` as an `int32`
0 or -1, text as a BSTR, a `Variant` parameter as `VT_BYREF | VT_VARIANT` to a Variant the
tool owns), `DispCallFunc` calls the stub with `CC_STDCALL` and a `VT_I4` status, and the
result Variant is read back to JSON in place (`SafeArrayPtrOfIndex`, no copies) and its
Variant type compared with the manifest's `result`. Every Variant the tool made, and
whatever the stub left in them, is cleared before it exits. Every command runs in a child
process (`tools/nimvbacheck/child.nim`): the tool starts itself again as `--child
<handle>` with its own command line, suspended, assigns it to a job with
`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`, then resumes it. A start that fails with error
1359 is tried at most three times in all, with 400 ms between tries
(`tools/nimvbacheck/retry.nim`),
because Wine's CreateProcessW returns that while the previous tool process's job is
still being torn down; no other error is retried. The parent's death, by any
means, closes that job and ends the child, which frees the temporary files. The child
writes its JSON object to that inherited delete-on-close temporary file while its
standard output and error go to a second one. The parent never loads the DLL; it prints
the child's object (with what the child printed as `output`), or one
`{"status":"crash",...}` object when the child ended
without one or ran past `--timeout` (then `TerminateProcess`). The tool's only handler
is `onUnhandledException`, in the parent and in the child, for its own defects (one JSON
object, exit 2); it is not a catcher for the DLL. Whatever ends the child, the parent
still reports. The job
also holds every process the DLL starts (Wine starts its debugger after an unhandled
exception, whatever the error mode): each one started during a command ends when the tool
exits, and so cannot keep the temporary files or the tool's output open.
`SetErrorMode(SEM_NOGPFAULTERRORBOX)` is inherited so Windows shows no dialog. `call` takes
`@<file>` (a JSON array) when the command line would mangle non-ASCII or is too short.
The file and the command-line text are refused, before any call, when a byte is not valid
UTF-8 (RFC 3629); the message names that byte's offset. `tools/nimvbacheck/utf8.nim` makes
that check, and replaces invalid UTF-8 in what a DLL printed before it is reported. Loading the DLL runs its start
code: check only a DLL you trust.
`tools/nimvbacheck/vbamodule.nim` reads a VBA module as text, not as VBA: logical lines
(` _` continuations joined, comments dropped), tokens (a string literal is one token), the
`Declare` statements (each parameter and the return type), `Attribute VB_Name` and the
file rules (ASCII, CRLF, lines of at most 1,023 characters), the generated header
(checked against `headerLabel(spec(host))` and required for every host), the public procedures with
their argument counts and parameter names, and the calls a hand-written module makes to
them (`--usage`, including `name:=` and a call in `Dim`/`ReDim` bounds; what that scan
cannot see is listed in the module's doc comment). `--bas` compares each
this-DLL `Declare` with the stub shape derived from the manifest (text as `ByVal
LongPtr`, a Boolean as `Long`, a Variant as `ByRef`, then a `ByRef ... As Variant` of any
name for the result, and `As Long`; an alias starting `nimvba_` is a support symbol, only looked up in the
DLL) and each `Public` wrapper with `vbaSignature` and `result`. In Excel a function a
cell may not use begins with the refusal. All other wrappers omit it.
Every export entry of a manifest must have the boolean `cell`; nimvbacheck treats a
manifest without it as malformed, exactly as it treats a non-boolean.

## Build and test

`config.nims` adds the library's source directory and selects ORC. `nim.cfg` holds the
project's own lines and the dependency paths from `atlas.lock`, which pins the
whole file and winim for checkout builds.
`nim depsCheck` verifies the whole `nim.cfg` agrees with the lock and that the
Atlas dependency paths exist.
It requires the exact project manifest recorded in the lock and reports missing
or unused lock entries. It follows direct and transitive Nimble requirements
and feature blocks explicitly selected on dependencies. A full commit pin must
match the locked commit. URL requirements and supported forge aliases match by
repository URL, including the owner. Line and block comments are skipped, and
blank or comment-only lines can appear inside multiline requirement lists.
`nim depsStatus` reports the locked and checked-out revisions. In a fresh clone,
`nim depsSync` fetches the missing checkout at the locked revision.

`nim test` and `nim asan` change to the checkout root before building and
running the runner. Nim opens the first test argument as a project file
relative to the folder you start from, so a path that does not lead to a file
there may be refused by Nim before the task runs; giving the test's name always
works. Later test arguments match by basename without the extension, regardless
of their folders.
Both tasks keep the executable and compiler cache in a private directory.
They forward compiler options that precede the task name and
follow Nim's convention of ignoring case and underscores in task names. Use
`nim test all` or `nim asan all` to pass runner options without naming a test.
When `nim test` or `nim asan` receives a leading separator, it refuses the
command and suggests the test names (or `all`), followed by the runner options.
`all` is reserved: the tasks stop when `tests/all.nim`, `tests/tall.nim` or either
name under `tests/windows` exists. `nimble test` runs the whole suite through
`nim test`. The nimble `test` task refuses arguments after `test`: it prints
`` nimble test takes no arguments: give test names and options to `nim test` ``
and exits 1. Nimble's own flags (such as `--help`) are Nimble's and behave as
Nimble defines.
`tests/tester.nim` builds each test separately using the runner's build mode and C
compiler, except a file marked `## Under Wine`, which is always cross-compiled with
Zig. The ASan task adds required Clang sanitizer flags after the caller's
`--flags` in each test compilation.
For nested builds, the runner sets `NIM_TEST_FLAGS` for each compiler and test
process with the C compiler or Wine cross-build flags, build mode, caller's
`--flags` and required flags, in that order. The runner replaces any inherited
value with one shell-quoted command line. It uses `quoteShellCommand` with
POSIX quoting on Linux and Windows quoting on Windows.
Each invocation has private binaries, compiler caches, and logs.
Each compilation and execution gets a fresh
temporary directory through `TMPDIR`, `TMP`, and `TEMP` (Wine runs share one `TMPDIR`,
through which Wine finds its server). This isolates files written during each retry. The
runner removes these temporary directories at the end of the invocation and when
it dies from an unhandled exception. On Linux, when the runner or its process
group receives SIGTERM, SIGINT or SIGHUP, it also kills every running compile and
test (each leads its own process group), removes them and exits with status
128 + the signal. On Windows a stop does none of this.

On Linux, after building the runner, `nim test` and `nim asan` pass their PID
and start time from `/proc/self/stat` in `NIMVBA_TEST_OWNER`. The runner strips
this variable before starting children. At startup and at each 20 or 50 ms
wait tick, including Wine setup, it checks that PID in `/proc`. A missing
process, a zombie or a different start time requests SIGTERM (status 143).
The first signal wins. The shell removes the private runner directory even
if Nim exits, including when a group SIGTERM, SIGINT or SIGHUP reaches that
shell. Direct runs have no watch. The watch cannot detect an ignored
signal, cover the initial runner build or interrupt a blocking `winFlags` read.

With `--compile-only`, the runner builds the same selection it would normally
run and skips execution.
Quoted spans in `--flags` keep spaces inside compiler arguments and preserve
backslashes in Windows paths.
The runner exits with status 2 before compiling tests if `--jobs` or `--timeout`
is outside its whole-number range (at least 1 and 0, respectively), or if
`--flags` contains an unterminated quote or a compiler run switch (`-r`, `--r`,
`--run`, or a single-dash word whose letters before `:` or `=` include `r`;
case is ignored). `--timeout:0` turns the limit off.
On Linux, while less than 6 GB of memory is available, the runner starts a compile
or a test only when none of its own is running, whatever `--jobs` says.
`NIM_DEV_MIN_GB` sets that number of GB; a value that is not a whole number of 0
or more is refused with status 2.
Before retrying a failure, the runner saves its
output in `<name>.fail.log` and reports it alongside the retry result.
Timeouts are recorded when the runner terminates a process. Programs that
return status 124 are reported with that exit code.
A run past its time limit is named in a flushed `LIMIT` line before the runner kills it,
and with `CI` or `GITHUB_ACTIONS` set every compile and run prints a `START` line as it
begins, so a log cut off by a job limit still names the step. The kill is bounded: on
Windows `taskkill /T /F /PID` (started with an argument list, its output kept in
`kill-<pid>.log`), elsewhere SIGKILL to the step's process group, then the process's own
termination after 5 seconds; a step still running 5 seconds after that is reported as
"could not be stopped" and the runner goes on. On Linux each wrapper requests
SIGTERM on parent death, whose handler SIGKILLs the process group the wrapper leads
and calls `_exit(1)` if the kill fails. The wrapper checks that its parent is still
the runner. Fork clears the signal setting, so the child requests SIGKILL on the
wrapper's death and checks its parent before exec. If either request fails, the step
exits with status 1 and puts the reason in its log. Even if SIGKILL ends a nested runner,
its wrappers and their groups die with it: the compiler or test, and xvfb-run with Xvfb.
A process that leaves its group with its own `setsid`, and the run's build and temporary
directories, can remain. On Windows the `--exec` wrapper reads only
the output that is there and ends with its test, so a process the test started that
keeps the output pipe open cannot hold the step.
The runner returns status 1 for failures and flaky tests.

The runner discovers `tests/t*.nim` and `tests/windows/t*.nim`. A file marked
`## Under Wine` is Windows-only: on Windows it is compiled and run natively; on
Linux it is cross-compiled for x64 Windows with the Zig flags of `nim winRelease`
(printed by `nim winFlags`, which on a Windows host prints only the DLL's CPU, as the
x64 builds are native there; those flags precede the build-mode flags) and run with
Wine, headless, in a private prefix that each invocation creates once and removes,
after stopping its Wine server, at the end, on a stop as described above, and when
the runner dies from an unhandled exception. On Linux, a detached helper starts
before Wine setup and waits on a pipe held by the runner. If SIGKILL ends the
runner, the helper stops that run's Wine server and processes, then removes its
private prefix and Wine `TMPDIR`. It keeps the run's logs and
its build directory, and records cleanup errors in `winecleanup.log`. If the helper cannot start or does not become ready,
every Wine test fails with that reason and the other tests still run.
If the helper cannot open `winecleanup.log`, that failure is an early exit on the
readiness pipe, not a missing log.
The prefix is
`nim/nimvba-tests/run-*/tmp/wineprefix` under `$XDG_CACHE_HOME`, or under the
temporary directory when that is unset. Without `zig`, `wine` or `wineserver` on
`PATH` the test is reported as skipped and the exit status does not change.

The tests it discovers cover type mapping (`ttypes`), the export list
(`texports`), compile-time refusals of unsupported export types (`trefuse`), borrowed views
that cannot leave their block (`tborrow`), the stub ABI of an
export DLL under Wine (`tabi` in `tests/windows/`), the generated VBA module and manifest (`tcodegen`), worksheet cell values (`tcell`),
what `import nimvba` shows (`tpublic`), a doc comment on every exported name of
`src/` and `tools/` (`tdocs`), the link check of `nim docs` (`tdoclinks`), the docs task's output
folder (`tdocsoutdir`), the dependency checker (`tdeps`), Nim file
formatting in `src/`, `tests/`, `tools/` and `examples/` (`tformat`),
the CI workflow's public-repository condition on each job (`tci`),
the container files' versions and commands (`tcontrib`),
the test runner (`ttester`, and `ttesterwine` for Wine tests and the runner built for
Windows), the
`nim test`, `nim asan` and `nimble test` tasks (`trunnercli`, whose nested runners use
an `XDG_CACHE_HOME` inside the test's temporary directory), the checker's UTF-8 handling (`tutf8`) and
retried child start (`tretry`), the command that runs `zig cc` and the Windows x64 flags
(`tzigcommand`), the Excel acceptance kit's rows (`tacceptrows`), kit check
(`tkitcheck`), workbook writer and reader (`tworkbook`) and result reader (`tacceptread`) and,
under Wine, the export forms (`tforms`), the example built as a DLL (`tmylib`), the
self-check export (`tselfcheck`), the checker on a fixture DLL (`tcheck`) and on the example
(`tcheckreal`), the acceptance kit's DLLs (`taccept`) and its staged build (`tacceptkit`),
borrowed Variant reads (`tmarshal_read`), result writes (`tmarshal_write`) and each
Windows call of both failing in turn (`tmarshal_fail`).

`tcheck` waits for the DLL stub before killing its checker, so the child is already in the
job and holds the temporary files. It tracks the child by parent process ID, and counts a
checker it started plus that checker's children, so a child that outlived its tool is still
seen after the parent has exited. It releases a concurrent checker to verify that it can
still report its result.

`tacceptread` checks relative and absolute UTF-8 workbook paths under an ASCII locale.
`nim acceptanceRead` starts Python with `-X utf8` so the reader decodes the workbook argument
before printing its diagnostic.

`nim hostcheckKit <host>` writes one kit for each `VbaHost` except excel and other to
`dist/<host>/`. Each kit has the host's generated module with the common runner appended,
the DLL and instructions for its VBA project. Set `NIMVBA_KIT_OUT` to change the parent folder. An empty setting is an error. The VBA runner finds the folder
of the loaded DLL by its last backslash and closes the report after each row. The final
message gives the row count, the number marked FAIL and the full report path.
`nim hostcheckRead -- <file>` (run from the repository root; the report may lie anywhere) prints the report and requires a PASS for each row.

The nested builds in `ttesterwine` use the caller's Zig global cache. Its timeouts
include available output tails, and a missed Wine start names its startup stage.

`nim docs` builds the API reference from the source comments into the folder `htmldocs`
beside `config.nims`, which it empties first, whatever the working directory. If that
path is a link or a placeholder, not a plain folder, or exists and is not a folder, the task stops with one line naming it
and deletes nothing. It documents the public module `nimvba`, then every module under
`src/nimvba/` as on Windows, and the index `theindex.html`. The public API is `nimvba`; a page of
another module is there because the module can be linked to, not because it is an API for users. `nim doc`
indexes an enum value with an anchor it does not write, so the task points those entries at
the enum. `tools/doclinks.nim` then fails the task on a relative link or source in a page
whose file or fragment is missing. See the [README](../README.md#development) for checkout
setup and commands.
