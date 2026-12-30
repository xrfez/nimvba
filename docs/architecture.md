# nimvba: architecture

nimvba turns Nim procedures into Windows DLL exports and generates the VBA module that
calls them.

## Modules

- `src/nimvba/` holds the implementation behind `src/nimvba.nim`.
- `tests/` holds the runner, shared build configuration and native tests. `tests/windows/`
  holds the Windows tests, which run under Wine on Linux. `tests/golden/` holds expected
  generated output. See [What the tests cover](#what-the-tests-cover).
- `examples/` holds the sample DLL and the Office kits. The Excel acceptance kit includes
  tools to write workbooks with VBA modules and read their results.
- `tools/` holds the dependency checker, cross-compiler wrapper and DLL checker.
- `contrib/devcontainer/` holds the contributor container setup.
- `deps/` holds local dependency checkouts. `atlas.lock` pins them and `nim.cfg` gives
  the compiler their paths.

The one dependency is [winim](https://github.com/khchen/winim) 3.9.0 or newer, for the
SAFEARRAY and COM Variant ABI and BSTR. A checkout uses the commit in `atlas.lock`;
Nimble and Atlas resolve winim themselves when they install nimvba.

### Public modules

- `src/nimvba.nim` re-exports `vbaExport`, `vbaFormula`, `vbaMap` and `Cell` with its kinds,
  constructors, worksheet error codes, equality, `toNumber` and `tryNumber`. The macros
  use internal modules in generated code. See `examples/mylib/` for an example of the public import.
- `src/nimvba/cell.nim` provides the standalone `nimvba/cell` import for owned worksheet
  values and their numeric conversions.
- `src/nimvba/marshal.nim`: borrowed reads, fresh results, and write-back into a
  caller's Variant. Internal to the library, not an API for users. Not re-exported.

### The export macros

`exports.nim` implements `{.vbaExport.}`, `{.vbaFormula.}` and `{.vbaMap.}`. The first
two share one typed macro body. A `vbaFormula` function may run in a worksheet cell. A
generated `vbaExport` function refuses a cell call before it reaches the DLL, with
`<name> cannot be used in a cell: it is not marked vbaFormula`.

Each pragma takes a `proc` or a `func`. Use one export pragma per proc, with `vbaFormula` for calls from both VBA and worksheet
cells. Export a separate proc for each concrete type and use distinct names for overloads.

For a per-cell proc with a different calling convention, the stub passes a `nimcall`
adapter to the mapper. A `nimcall` proc goes directly to the mapper.

The compiler resolves the parameter and result types before the macro checks the
signature. It follows aliases and `distinct` types to their base. `ExportTypes` in
`types.nim` supplies the closed list of supported types and the list shown in errors.
The compiler reports unsupported types at the proc's line and names the parameter
and its type. The proc stays as written and remains callable from Nim.

On Windows the macro adds a stub named `<name>_<hash8>`. It records the export in
`registry.nim`'s compile-time list, `vbaExports`, along with its doc comment, parameter
names and Nim and VBA types, result and whether a cell may call it. The list gathers
exports across all modules in the compilation. The library build writes the files
from that list as described under [The generated module](#the-generated-module).

The symbol ends in eight lowercase hex digits from the FNV-1a hash of the resolved
signature. That signature includes the form, the proc name, each parameter's name,
resolved type, shape, write-back and default, and the result's type and shape.
A changed symbol prevents a declaration for the old signature from binding. An alias
of the same base type keeps the symbol. The cell permission is outside the hash
because it affects the VBA wrapper and the stub stays the same.

### The stub and its status codes

Each Windows stub has the same calling convention and result parameter.

```c
int32_t __stdcall <name>_<hash8>(<arguments>, VARIANT *result);
```

The generated `Declare` passes numbers `ByVal`, using the same types as the
[public VBA function](guide/pass-values.md#which-type-for-what). Their results
are `Integer` (`VT_I2`), `Long` (`VT_I4`), `LongLong` (`VT_I8`), `Byte`
(`VT_UI1`), `Single` (`VT_R4`) or `Double` (`VT_R8`) in the result Variant.
A `bool` argument is declared `ByVal As Long`. The stub reads zero as false
and any other value, including VBA's `True` (-1), as true. The result is a
VBA `Boolean` (`VT_BOOL`) in the Variant.

A `Declare` parameter typed `As String` would convert text to the ANSI code
page. The generated function instead passes `StrPtr` to a `ByVal As LongPtr`
parameter. The stub reads the BSTR's UTF-16 data using its length prefix, which
preserves embedded NULs, and decodes it strictly to UTF-8. A null pointer,
as from an unassigned VBA string, reads as an empty string. A text result is
a VBA `String` (`VT_BSTR`) in the Variant.

Lists, tables and `Cell` are declared `ByRef As Variant`. The stub passes the
pointer to the caller's Variant to `marshal.nim`'s `read`. The caller
supplies an Empty result.

| Status | Meaning | `result` holds |
|---|---|---|
| 0 | The call succeeded | The value, or Empty for a proc with no result |
| 1 | An argument could not be used because of invalid UTF-16, a wrong cell kind or an unsupported shape | `<proc>: <message>`, for example `<proc>: <parameter>: row R, column C holds ...` |
| 2 | A `CatchableError` reached the stub, or it could not deliver a result or write-back. Examples include ragged tables, integers too large for a cell, invalid UTF-8 and typed arrays that cannot hold the replacement. | `<proc>: <message>` |
| 3 | A `Defect` or other exception reached the stub, or the starting thread called back during a `--noMain` start | `<proc>: <message>` |

A `Defect` can be an overflow, a division by zero, an index or range error, or a
failed assertion. The next call can run after a caught exception. Allocations
held by the failing call can leak when a `Defect` is caught.

In a DLL build (`--app:lib`), the macro rejects `--panics:on`, `-d:nimPanics` and
`--exceptions:quirky` at the exported proc because a Defect must reach the stub.
It emits a `compileOption` check with `{.error.}` beside the stub for each of
`overflowChecks`, `boundChecks`, `rangeChecks`, `objChecks`, `fieldChecks` and
`assertions`. The compiler sees the options in effect at the proc, including
`-d:danger`, `--checks:off`, config files and a `{.push.}` above the proc.
`-d:release` keeps all six checks. A DLL with only the built-in exports skips
these checks.

A `{.push checks: off.}` inside the proc body and options in helpers and dependencies
are outside those checks. Code built that way can give a wrong result or end Excel.
A nil dereference, a stack overflow, `quit()` and memory errors through `cast`,
`ptr` or C code can also end Excel. Check a float before converting it to an integer,
since NaN or a value outside the target type's range can give a wrong result or
end Excel.

`abi.nim` writes scalar results and messages as raw VARIANTs. Text goes through
`marshal.nim`'s `decodeUtf16` and `toBstr`, the shared UTF-16/UTF-8 conversion.
The conversion is strict on every platform, with a lenient `toBstr` path for
failure messages. `toBstr` counts the UTF-16 units before allocating one BSTR.
In strict mode, malformed UTF-8 fails before allocation. The writer counts leading
ASCII bytes directly and widens them in the write pass.

An unhandled exception in top-level code or a failed Nim memory allocation ends
Office before the stub can report an error. Load files and settings inside an
exported proc so VBA can handle failures. Check sizes from cells before allocating
memory.

### Starting the runtime

With `--noMain`, the first stub call starts the Nim runtime. An interlocked
compare-and-swap on static C data lets one caller run `NimMain`. A second thread
waits for startup to finish, then runs normally. A thread-local flag marks the
thread inside `NimMain`. If top-level Nim code calls back into the DLL on that
thread, the stub returns status 3 with `<proc>: called while the library is starting`.

Without `--noMain`, the `DllMain` emitted by Nim starts the runtime when Windows
loads the DLL. The initialization of `abi.nim` claims the started state if it
is still idle. A callback on the loading thread runs normally after that claim.
VBA calls from one host thread. Calls from other threads are supported only as
far as protecting runtime initialization.

### The built-in exports

`builtins.nim` supplies three fixed names with the same stub ABI. They are compiled
once per DLL, even when several modules export procs. The export list and manifest
omit them.

- `nimvba_about(result)` returns `built <date> <time>, nimvba <version>, Nim <version>, <debug|release>`.
- `nimvba_echo(value, result)` copies a supported value cell by cell in its original
  shape with an identity callback to `marshal.nim`'s `mapCells`.
- `nimvba_selfcheck(probe, result)` reads the probe through `marshal.nim`'s `read` and
  compares each element's type and value with the fixed list in `selfcheck.nim`.
  It returns `ok, nimvba <version>` or a line naming the first difference.

### The generated module

`codegen.nim` has two pure renderers. `renderBas` produces the VBA module named after
the DLL, with private `Declare`s and one public `Function` or `Sub` with its doc comment
per export. `<Name>_Put` writes a scalar, list as one row or table to `Value2`.
`<Name>_Unload` frees the DLL for a rebuild. `<Name>_SelfCheck` sends the array rendered
by `selfCheckLines` from the fixed list to `nimvba_selfcheck` and returns its answer:
`ok, nimvba <version>`, or the first value that did not arrive as sent.

The Declare statements, helpers and procedures are under `#If Win64`. The `#Else`
branch declares every public name as a `Variant` stub that raises 20001, so the
module compiles in 32-bit Excel. The 64-bit procedures load the DLL on first use.
Excel looks beside the workbook. For a OneDrive or SharePoint URL, the lookup tries
the corresponding path under local OneDrive folders.

`Bind` compares DLL handles to detect an already loaded copy from another folder.
It raises 20001 if the handle for the bare DLL name differs from the handle for
the workbook's DLL. A path of at least 260 characters raises 20001 with its length,
even if another OneDrive candidate might be shorter.

The wrappers, cell helpers and `<Name>_SelfCheck` handle errors around the Declare
call alone. Error 453 marks the module unready, runs `Bind` again and retries that
call once. Excel looks up the entry point again, so the retry avoids a stale
address. A second 453 raises 20001. Other Declare errors are re-raised with their
number, source and description. The library raises its own errors outside that
handler. Each `On Error Resume Next` clears `Err` before the probed statement and
reads that statement's result. See the [error table and `Err` warning](limits.md#error-numbers).

`renderManifest` produces the JSON with `host`, `dll`, `module`, the `nimvba` version
and each export's name, symbol, form, `cell`, doc comment, parameters, result and
VBA signature. Parameter entries include the Nim and VBA types, write-back and
default. Floating-point defaults must be finite in the parameter type, including
after rounding to `float32` for a VBA `Single`. Both files use ASCII and CRLF. In
module comments, tabs become spaces and non-ASCII characters become `?`. The
manifest preserves the comment with JSON escapes.

A library build rewrites both complete files once per export, beside the output
DLL. For example, `-o:out/MyLib.dll` gives `out/MyLib.bas` and `out/MyLib.json`.
`nim check` writes neither file.
The DLL base name becomes the VBA module name. The compiler refuses a base name that
would hide a VBA procedure or value the generated code uses for the selected host.
For example, every host's module calls `Left`, and the Excel module uses `Range`.
The macro creates the output folder with the host shell before the compiler links.
A POSIX host probes each file before writing so that an error names the path
and the shell's reason. Windows checks the directory, and a write failure can
still produce a compiler stack trace.

A failed build can leave freshly generated files beside an older DLL. If a
signature changed, binding raises 20002 and names the mismatched functions.
When the signatures still match, the module calls the older DLL until the build
succeeds.

### Hosts

`src/nimvba/hosts.nim` supplies the module header and DLL folder lookup. The build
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

Before rendering, `renderBas` checks a custom `HostSpec`. Its `program`, `fileNoun`
and any nonempty `locationAdvice` must be printable ASCII without double quotes.
`program` and `fileNoun` must be nonempty. The `folderExpr` VBA expression must be
nonempty printable ASCII and may include quotes. The host overload checks each
built-in spec by the same rules.

### Names

`vbanames.nim` checks names at the exported proc's line in a library build. The
error names the pragma. The DLL base name must be a VBA identifier of at most
31 characters. It cannot be a VBA keyword or a name used in a host folder lookup,
such as `ThisWorkbook`, `MacroContainer`, `CodeProject`, `ActivePresentation`
or `Environ`.

An export or parameter cannot use a VBA keyword, a cell reference like `A1` or
`R1C1`, or a name the module generates or uses. `XFD1048576` is the last worksheet
cell. `XFE1` and `A1048577` are outside that grid. Reserved module names include
`Mid` and names starting with `nv_`, `nvc_`, `nvs_` or `nvl_`. Generated locals
use `nvl_` so that an export or parameter cannot hide a Declare or another module
name. VBA compares names without regard to case. `left` is refused as an export
and allowed as a parameter.

The keywords are the words Excel for Microsoft 365 (64-bit) rejected as variable,
parameter and procedure names in December 2026, plus names beginning with `VB_`.
`nim check --app:lib` enforces the naming rules too. Without `-o` it has no DLL
name, so the DLL name and names derived from it, such as `MyLib_Put`, are checked
when the DLL name is available.

An export warns once per build when a library targets an OS other than Windows or when a
`.dll` output name is used without `--app:lib`.

`src/nimvba/excelnames.nim`: the names of Excel's own worksheet functions, which
`{.vbaFormula.}` and `{.vbaMap.}` refuse; updated by hand from Microsoft's list. The same
check refuses a proc named `r`, `c` or `rc` in any letter case under those two pragmas, and
one named as any of 103 Excel 4.0 macro functions (`step`, `run`, `error`, ...), which Excel
refuses in a cell formula; that list is the second one in the module, copied from what
desktop Excel refused in December 2026.

### Worksheet values

Mixed Nim callbacks can take and return `Cell` by value. The `kind` discriminant
selects Empty, a `float64` number, a Boolean, a Nim string, or a signed 32-bit
worksheet error code. Strings retain their bytes, and errors retain their raw codes.
Use `errorCell(errNA)` to construct `#N/A` and `cell.errorCode == errNA` to recognize it
in a `ckError` cell. Both the kind and payload participate in equality, which uses
byte comparisons for text and ordinary `float64` comparisons for numbers.
`toNumber` is the value a cell contributes
to worksheet arithmetic: a finite number unchanged, Empty as 0, a Boolean as 1
or 0, and text only when it is a plain decimal number: an optional sign, digits
with an optional decimal point, an optional exponent, and spaces around it. Any
other text ("1,000", "$5", "50%", "1/2/2020", "1_000", "0x10", "inf") and text
too large for a cell raise `ValueError`. A value too small to be a float64
rounds to 0. A number that is not finite and an error cell also raise
`ValueError`. `tryNumber` uses the same conversion and returns `none` in those cases.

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
result. Each dimension's element count comes from the SAFEARRAY descriptor, so
no lower bound can wrap it. A dynamic array that was never dimensioned reads as an empty `seq` or a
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
otherwise the error says to declare the variable `As Variant`, as it does for
any typed scalar. A typed array that was never dimensioned takes an array of its own element type. An array
VBA frees itself (`FADF_FIXEDSIZE`, `FADF_STATIC`, `FADF_EMBEDDED` or
`FADF_AUTO`, as from `Dim a(1 To 3) As Double`) is refused untouched on both
paths: "a fixed-size array cannot be replaced; declare it without bounds or As
Variant". A locked array is refused untouched: "the array is in use, for
example by a For Each over it; call this after the loop". `replace` runs after
the `withBorrow` block of the same argument has ended: the stub reads a copy
inside the block, runs the proc, then replaces. Inside the block the array is
still locked, and `replace` refuses it with that message.

`mapCells` and `mapNumbers` read the input to `vbaMap` in storage order without
copying the array. They return a new scalar or a 1-based Variant array of the same
shape. `mapCells` calls the `Cell` proc once for each cell, including Empty and errors.

`mapNumbers` calls the `float64` proc once for each cell that counts as a number.
A finite Double in a Variant slot goes straight to the proc. For other cells,
`tryNumber` converts finite numbers, Empty (0), true (1), false (0) and plain
decimal text that fits in a finite number. Worksheet errors pass through unchanged.
Other cells that cannot be converted become `#VALUE!`. A non-finite result becomes
`#NUM!` in that cell alone.

If the proc raises, the whole call fails. VBA reports error 20003 with
`<proc>: the value: <message>` for one value or `<proc>: row R, column C: <message>`
for an array, counting from 1. An unreadable cell raises `MarshalError`. A result
cell that cannot be written or a result Windows cannot allocate, lock or unlock
raises `ValueError`.

`replace` is `prepare` (build the replacement and check the caller's Variant can take it,
changing nothing) followed by `commit` (move the new one in; the old value is freed
when the replacement is destroyed, after every commit of the call).
A stub with several write-back parameters prepares each before the first commit,
so a refusal of any leaves every caller variable as it was. When the same VBA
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
(checked against `headerLabel(spec(host))` and required for every host: after the DLL's name
it holds `, for Word`, `, for Access`, `, for PowerPoint`, `, for Outlook`, `, for this program`
for `other`, and no suffix for Excel), the public procedures with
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

### Set up a checkout

From a fresh checkout, use Nim 2.4.4 and Git.

```sh
nim depsSync
nim depsCheck
nim depsStatus
```

`nim depsSync` clones missing dependencies and moves managed checkouts to
the commits in `atlas.lock`. It skips bind mounts and linked checkouts.
It refuses dangling links and a linked `deps/` directory. Before moving a
checkout, it checks for local changes and requires a branch or tag that
contains the current commit.
Git's search for a checkout stops at `deps/`.
`nim depsStatus` compares locked and checked-out revisions.
`config.nims` adds the library's source directory and selects ORC. `nim.cfg`
holds the project's own lines and the dependency paths. The lock pins the
whole file and winim for checkout builds.

`nim depsCheck` compares the whole `nim.cfg` and the recorded Nimble manifest
with the lock and checks that the Atlas dependency paths exist. It numbers the
differing `nim.cfg` lines on both sides and reports checkout revision mismatches
as notes. Direct and transitive requirements, including those of explicitly
selected dependency features, must account for the lock entries. Explicit
40-digit hexadecimal commit pins must match the lock. URL requirements, including `gh:` and `gl:`
aliases, must match the locked repository and owner. The check skips line and
block comments and reads multiline requirement lists across blank and comment
lines.

### Run the tests

```sh
nim test
nim asan ttypes
nimble test
```

Run `nim test` or `nim asan` from any directory in the checkout on Linux or
Windows. Both build and run the test runner from the checkout root, using a
private runner executable and compiler cache. Each invocation has private build
and log directories. Every compile and run, including retries, gets a fresh
temporary directory through `TMPDIR`, `TMP` and `TEMP`. Wine runs share a
`TMPDIR` so Wine can find its server.

`nimble test` runs the whole suite through `nim test`. The Nimble task refuses
arguments after `test` with status 1 and the message
`` nimble test takes no arguments: give test names and options to `nim test` ``.
Nimble itself handles its own flags such as `--help`. The Python tests need
Python 3.10 or newer.

### Choose tests and options

```sh
nim test tcodegen
nim -d:release test tcodegen
nim test all --compile-only
nim test all --no-display
nim test tcodegen --compile-only
nim test tcodegen --flags:'--path:"dir with space"'
```

The runner discovers `tests/t*.nim` and `tests/windows/t*.nim`. Test names are
file basenames without the extension and must be unique across both directories.
Nim opens the first test argument as a project file relative to the folder you
start from. Use the test name to avoid a path that Nim may refuse before the
task runs. Later arguments match by basename regardless of their folders.

Put compiler options such as `-d:release` and `--cc:clang` before the task
name. Nim ignores case and underscores in task names, so `Test` also works.
Put runner options after the test names. Use `nim test all` or `nim asan all`
to pass runner options without selecting a test. On its own, `all` selects the
same tests as omitting it. It is reserved. Both tasks stop if `all.nim` or
`tall.nim` exists in either test directory. If a leading separator reaches
either task, it refuses the command and suggests test names or `all` followed
by runner options.

`--compile-only` builds the tests that would otherwise run under the current
filters. Omit the names to build all eligible tests. Quote spans inside
`--flags` to keep spaces in one argument. The example above passes one path
argument. The parser preserves backslashes in Windows paths.

The runner exits with status 2 before compiling tests unless `--jobs` is a
whole number of at least 1 and `--timeout` is a whole number of at least 0.
It also exits with status 2 if `--flags` contains an unterminated quote or a
compiler run switch. The switches are `-r`, `--r`, `--run` and single-dash
words whose letters before `:` or `=` include `r`, ignoring case.
`--timeout:0` turns the limit off.

The runner passes the build mode and C compiler to each test. Wine cross-builds
use Zig. For every compiler and test process, `NIM_TEST_FLAGS` contains the
C compiler or Wine cross-build flags, the build mode, the caller's `--flags`,
then the required flags. For `nim asan` the required flags enable
AddressSanitizer with Clang. The runner replaces any inherited value with one
command line using `quoteShellCommand` and the host's shell quoting rules.

On Linux, while less than 6 GB of memory is available, the runner starts a
compile or test only when none of its own is running, whatever `--jobs` says.
`NIM_DEV_MIN_GB` sets that threshold in GB. A value outside the whole-number
range of 0 or more is refused with status 2.

### Wine tests

```sh
nim winFlags
```

A file marked `## Under Wine` in its opening doc comments is Windows-only.
On Windows the runner compiles and runs it natively. On Linux the runner uses
the Zig flags from `nim winFlags` to cross-compile for Windows x64, then runs the
test without a display. These are the flags of `nim winRelease` and precede
the build-mode flags and `--flags`. On Windows, `nim winFlags` prints only the
DLL's CPU flag.

Install `zig`, `wine` and `wineserver` on `PATH`. A compile-only run needs
only `zig`. If a required tool is missing, the test is reported as `SKIP` with
the missing tool and counted as skipped. This does not change the exit status.
`nim asan` skips Wine cross-builds.

The runner creates one private Wine prefix per invocation at
`nim/nimvba-tests/run-*/tmp/wineprefix` under `$XDG_CACHE_HOME` or, when unset,
under the temporary directory. At the end, after a Linux stop or on an
unhandled exception, it stops the Wine server before removing the prefix.

On Linux a detached helper starts before Wine setup and waits on a pipe held
by the runner. If SIGKILL ends the runner, the helper stops that run's Wine
server and processes and removes its private prefix and Wine `TMPDIR`. It
keeps the logs and the build directory and records cleanup errors in
`winecleanup.log`. If it cannot open that log, the readiness pipe reports an
early exit. If the helper cannot start or become ready, Wine tests fail with
the reason and the other tests still run.

### Stops and time limits

The runner removes the temporary directories at the end and on an unhandled
exception. On Linux, when it or its process group receives SIGTERM, SIGINT or
SIGHUP, it kills each running compile and test's process group, cleans up and
exits with status 128 + the signal. Ctrl-C and `timeout` can signal the group.

On Linux, after building the runner, `nim test` and `nim asan` pass their PID
and start time from `/proc/self/stat` in `NIMVBA_TEST_OWNER`. The runner strips
this variable before starting children. It checks that PID at startup and at
each 20 or 50 ms wait tick, including Wine setup. A missing process, a zombie
or a different start time triggers the same cleanup with status 143 (SIGTERM).
The first signal wins. The waiting shell removes the private runner directory
even if Nim exits, including when a group SIGTERM, SIGINT or SIGHUP reaches it.
A directly started runner has no owner watch. The watch cannot cover the
initial runner build, interrupt a blocking `winFlags` read or detect a signal
that Nim ignores, such as SIGINT while waiting for its shell.

On Linux each step wrapper requests SIGTERM on parent death and verifies that
its parent is still the runner. The handler sends SIGKILL to the process group
and calls `_exit(1)` if the kill fails. Fork clears the signal setting, so the
child requests SIGKILL on the wrapper's death and checks its parent before
exec. If either request fails, the step exits with status 1 and the reason
appears in its log. Even if SIGKILL ends the runner, this stops the compilers,
native tests and xvfb-run with its Xvfb. A process that leaves its group with
`setsid` can survive. Build and temporary directories can remain after
SIGKILL. Windows has no corresponding stop cleanup.

Each test run has a time limit in seconds (default 900). The runner uses the
same limit for Wine server startup and prefix creation together. It replaces
any inherited `NIM_TEST_TIMEOUT` with the configured number of seconds, with
`0` for an unlimited run. When a test passes its time limit, the runner
immediately prints
`LIMIT  run <name> passed its limit of <seconds>s; stopping it`. With `CI` or
`GITHUB_ACTIONS` set, it also prints `START  compile <name>` and
`START  run <name>` as each step starts, so a truncated job log still names
the step. Compiles have no time limit. A test stopped at the limit is reported
as timed out. A program that returns 124 is reported as `exit 124`.

The Wine runner test (`ttesterwine`) shares one deadline across its nested
compiles, prefix setup and runs. It leaves up to 30 seconds of
`NIM_TEST_TIMEOUT` for cleanup. Started by hand without that variable, it uses
870 seconds. A value of `0` removes the shared deadline. Checks for prompt
signal handling and Wine teardown keep their own short limits.

On Windows the runner starts `taskkill /T /F /PID <pid>` with an argument list
and saves its output in `kill-<pid>.log` beside the test logs. On Linux it sends
SIGKILL to the step's group. After 5 seconds it tries to end the wrapper alone
with `TerminateProcess` on Windows or SIGKILL elsewhere. On Linux this also
ends the direct child. Further descendants can survive. A wrapper still
running 5 seconds later is reported as
`timed out after <seconds>s and could not be stopped`, and the runner goes on.
On Windows the `--exec` wrapper reads only the available output and ends with
its test, so a child keeping the pipe open cannot hold the step. If a process
still holds a file and prevents cleanup on Windows, the runner names the
directory it leaves behind.

When the runner retries a failure, it saves the first result as
`<name>.fail.log` and writes the retry to `<name>.log`. A test that passes on
retry is reported as flaky alongside the first failure. Failures and flaky
tests both give the run status 1.

### What the tests cover

- `ttypes`: Nim-to-VBA type mapping.
- `texports`: the `{.vbaExport.}` macro and its list of exports.
- `trefuse`: compile-time refusals of unsupported export types.
- `tborrow`: borrowed views that cannot leave their block.
- `tcodegen`: the generated VBA module and manifest against golden files, name
  rules and the files a library build writes.
- `tcell`: standalone worksheet cell values.
- `tpublic`: what `import nimvba` exposes and what it keeps internal.
- `tdocs`: doc comments on every exported name in `src/` and `tools/`.
- `tdoclinks`: links in the HTML produced by `nim docs`.
- `tdocsoutdir`: the docs task's output folder.
- `tpages`: Markdown links and headings, whether the documentation index
  reaches every page, and whether `docs/api.md` matches `nim apidoc`.
- `tdeps`: the dependency checker.
- `tformat`: Nim formatting in `src/`, `tests/`, `tools/` and `examples/`.
- `tci`: the public-repository condition on each CI job.
- `tcontrib`: contributor image contents, build instructions and the CI container job.
- `tcontainer`: matching Nim download sources, checksums and version mentions in CI and the contributor setup.
- `thostcheckread`: the host report reader accepts a complete report and rejects failed or missing rows.
- `thostcheckrunner`: the kit task, runner text and instructions for each host.
- `ttester`: the test runner.
- `ttesterwine`: Wine tests and the Windows runner under Wine. Its nested
  builds reuse the caller's Zig global cache. Timeouts include available log
  tails, and a missed Wine start names the startup stage.
- `trunnercli`: the `nim test`, `nim asan` and `nimble test` tasks. Its nested
  runs use a private `XDG_CACHE_HOME` removed with the test's temporary directory.
- `tutf8`: UTF-8 replacement in reported `output` and the byte offset of text
  that is invalid under RFC 3629.
- `tretry`: retrying a child start only on error 1359, at most three times.
- `tzigcommand`: the command that runs `zig cc` and the Windows x64 flags.
- `tacceptrows`, `tkitcheck` and `tworkbook`: the Excel acceptance kit's rows,
  kit check and workbook writer and reader, respectively.
- `tacceptread`: the acceptance result reader, including relative and absolute
  UTF-8 workbook paths under an ASCII locale.

The tests in `tests/windows/` include the following DLL and worksheet checks.
On Linux they run under Wine.

- `tabi`, `tforms` and `tmylib`: DLL stubs, export forms and the example built
  as a DLL, respectively.
- `tselfcheck`: the self-check export.
- `tthreads` compares the [worker example](limits.md#threads-inside-one-call) with one and
  four workers in release and debug builds. An error reported by a worker or a caught
  `IndexDefect` comes back as status 2, and the next call works. A failed third start
  returns only after the first two workers end. An uncaught worker exception ends the
  process with exit code 1. Under Wine, 1,000 four-worker calls left no live workers and
  4,000 ended worker handles. The increase in committed memory after the first 200 of
  2,000 reported errors was at most 1 MB.
- `tcheck`: `nimvbacheck` on a fixture DLL with hand-written manifest and
  modules in `fixtures/check/`. It waits for the DLL stub to enter the job
  and hold its temporary files, then kills the checker. It tracks children by
  parent process ID, so a child that outlives its checker is still counted.
  It checks that the child and temporary files are gone and that a concurrent
  checker, once released, can still report JSON.
- `tcheckreal`: the checker on the example DLL.
- `taccept` and `tacceptkit`: the acceptance kit's DLLs and staged build.
- `thostcheckkit`: builds each Windows x64 host kit and loads its DLL with `nimvbacheck`.
- `tmarshal_read` and `tmarshal_write`: borrowed Variant reads and worksheet
  result writes.
- `tmarshal_fail`: each Windows call in the read and write paths failing in
  turn, using the fault seam `-d:nimvbaFaults`.
- `tmarshal_allocs`: the Nim allocation budget for reading worksheet arrays.
- `treadme`: builds the DLL from the code blocks of
  [Getting started](guide/getting-started.md) and calls it.

### Formatting and reference pages

```sh
nim fmt
nim docs
```

`nim fmt` formats the library, tests, tools and examples with nph. CI checks
formatting with nph 0.7.0 on Linux. `nim docs` empties the `htmldocs/` directory beside `config.nims`
regardless of the working directory. If the path is a link, a placeholder or
another existing object besides a plain directory, the task stops with one
line naming it and deletes nothing.

`docs/api.md` is written by `nim apidoc` (`tools/apidoc.nim`) from the doc comments of
`src/nimvba.nim`, `src/nimvba/cell.nim` and `src/nimvba/exports.nim`. Run it after
changing one of those comments; `tests/tpages.nim` fails while the page is stale.

The docs task builds the API reference from source comments. It documents the
public module `nimvba`, builds pages for every module under `src/nimvba/` as on
Windows and creates `theindex.html`. The individual module pages are link
targets. The public API is `nimvba`. `nim doc` indexes enum values with anchors
it does not emit, so the task points those entries at the enum.
`tools/doclinks.nim` fails the task if a relative link or source points to a
missing file or fragment.

### Build the example DLL

Build the example on Windows with
`nim c --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim` or
`nimble example_mylib`. On Linux, `nim winRelease` uses Zig and Bash to
cross-compile the same Windows x64 DLL. Testing the DLL from Excel requires
Windows.

### Office kits

#### Host check kits

Run `nim hostcheckKit word|access|powerpoint|outlook` with one host name.
Each call builds one kit in `dist/<host>/`. The choices are the `VbaHost` values
other than `excel` and `other`. The kit contains the DLL, the host's importable
VBA module with the common runner appended and a `README.txt` for its VBA
project. Set `NIMVBA_KIT_OUT` to change the parent folder. An empty setting is
an error.

The VBA runner uses the loaded DLL's last backslash to find its folder and
closes the report after each row. Its final message gives the row count,
the number marked FAIL and the full report path.
Run `nim hostcheckRead -- <file>` from the checkout to print the returned
report and require a PASS for every row. The report can be anywhere.

#### Excel acceptance kit

Run `nim acceptanceKit` to build the Excel acceptance kit with the same x64
flags as `nim winRelease`. It writes `dist/NimAccept/` and
`dist/NimAccept-Excel.zip`, with the DLLs, one workbook `Acceptance.xlsm`
containing six VBA modules, the `.bas` files, `README.txt` and `KIT.txt`.
`KIT.txt` records the commit and each file's SHA-256. The task reopens the
zip and workbook and fails if they differ from the build. It protects a
workbook saved in Excel and copied back. Move that workbook before rebuilding.

Use `NIMVBA_KIT_OUT=<folder> nim acceptanceKit` to put the kit and zip in
another folder. The folder can be absolute or relative to the project.
Pass it through the environment because Nim can open a folder argument as
the project and skip the task.

Run `nim acceptanceRead <workbook>` for a workbook inside the checkout, such
as in `dist/`. For a workbook at any path, run
`python3 -X utf8 -B examples/acceptance/results.py <path> [--work]` from
the checkout root. The Nim task starts Python in UTF-8 mode as well, so
diagnostics preserve UTF-8 paths even under an ASCII locale.

The reader prints the first sheet of a workbook saved after `RunAcceptance`,
whatever that sheet is named. The table columns are Row, Result and Detail.
Numbers use 17 significant digits. The first line names the sheets and a
summary line counts each result. The reader exits with status 0 only when
every row is `ok` or `fact`. Add `--work` to also print the second sheet.
