# Limits and errors

## Is it the right tool?

**A DLL helps when**

- You have heavy work to do on a whole range or array and can pass it in one call.

**A DLL does not help when**

- Most of the time goes into reading and writing cells one by one.
- Thousands of tiny calls each pay the cost of crossing from Excel into the DLL.
- A built-in formula already does the work.

Both calculations started with 20,000 x 96 numbers in an array.
The table gives times in seconds from two runs in 64-bit Excel.

| Work | VBA | DLL | Speedup |
|---|---|---|---|
| Multiply every number by 3 | 0.12–0.16 | 0.04–0.05 | About 3× |
| Find the median of each row | 2.42 (insertion sort) | 0.14–0.15 (Nim's `sorted`) | 16–17× |
| Read the range | 0.15–0.25 | 0.15–0.25 | |
| Write 20,000 x 96 results | 15–16 | 15–16 | |
| Write one column of 20,000 results | 0.18–0.19 | 0.18–0.19 | |

So the DLL pays when the work is heavy or the result is small.

The [`z-loop` measurements](../examples/acceptance/README.md) used Excel 16.0.20625 in
a Windows 11 VM with 8 cores of a Ryzen 9 3950X and other programs running.
The ratios were about the same in both runs.

| Tool | Where you write the work | Excel recalculation | What users need |
|---|---|---|---|
| nimvba | Nim, called from VBA | VBA calls run on Excel's main thread and block until they return. One call can start its own workers. | The workbook with its generated module and the companion DLL. Nothing is installed. |
| Excel-DNA | .NET, in an Excel `.xll` | Thread-safe and asynchronous functions. | Each user loads the add-in. It can be packed into one file. A separate IntelliSense add-in gives help while typing. [Excel-DNA introduction](https://excel-dna.net/docs/introduction/) · [Performance](https://docs.excel-dna.net/exceldna-performance/) |
| PyXLL | Python, in an Excel `.xll` | Thread-safe and asynchronous functions. | Each user needs a licence. Python can be installed or bundled. [Licensing](https://support.pyxll.com/hc/en-gb/articles/4760774282387-How-many-PyXLL-licenses-do-I-need) · [Distribution](https://www.pyxll.com/docs/userguide/distribution.html) |
| xlwings | Python | Worksheet functions on Windows. | Python and the add-in, or a PRO installer that brings Python along. [Installation](https://docs.xlwings.org/en/stable/installation.html) · [Release notes](https://docs.xlwings.org/en/0.27.4/release.html) |
| LAMBDA | An Excel formula | — | The workbook. |

Take an .xll tool when you need Excel to recalculate thread-safe functions on several cores.
An .xll can also provide asynchronous functions. [Multithreaded recalculation](https://learn.microsoft.com/en-us/office/client-developer/excel/multithreaded-recalculation-in-excel) · [Asynchronous functions](https://learn.microsoft.com/en-us/office/client-developer/excel/asynchronous-user-defined-functions)

Take nimvba when you want to call Nim from VBA or ship an Excel workbook with its own DLL.
Use one call per block of data to keep worksheet reads and writes in bulk.

## Where it runs

The DLL targets Windows x64 and the generated module requires 64-bit Office for Windows.
In 32-bit Excel for Windows, even `Slices_SelfCheck` raises error 20001 with
`Slices.dll is a 64-bit library and needs 64-bit Excel for Windows.`
See [What works where](guide/hosts.md#what-works-where) for the programs checked.

Office on the web, Office for Mac, Power BI and new Outlook are outside that scope.
The Nim source compiles on Linux for tests, and Linux can build the Windows DLL.
Building on macOS is untested.

## Error numbers

The generated module uses its name as the source of these VBA errors.

| Number | What happened | What to do first |
|---|---|---|
| 20001 | The module could not locate or load the DLL. This includes a missing file, a path of 260 characters or more, 32-bit Office, and a file that Windows rejects as a 64-bit library. It also includes a copy already loaded from another folder or a DLL replaced while VBA still holds the old copy. It also comes from `<Name>_Unload` when the DLL stays loaded, and from `<Name>_Use` when the folder changes. | Read the description and run the module's `_SelfCheck` from VBA. Check the reported path and host. If VBA holds another copy, close the host and reopen the file with the intended DLL. |
| 20002 | The module and DLL disagree. The description names the functions that changed or are missing. | Remove the old module and import the `.bas` built with this DLL. |
| 20003 | The call failed. It can come from the DLL or from the VBA wrapper itself, for example for a Range with more than one area or a VBA-only function called from a cell. | From a cell you see only `#VALUE!`: call it from VBA or use `{.vbaFormula.}`. Read `Err.Description` for the function and the problem. Check the input or the Nim proc named there. |

A call of a library function clears `Err`, so read `Err` before the next call.

[nimvbacheck](guide/check-dll.md) reports the DLL stub's status directly.
Status 1 means an argument could not be read. Status 2 means the proc raised an ordinary
exception or the result or write-back could not be delivered. Status 3 means Nim caught a
`Defect` or the starting thread called back into a [DLL built with `--noMain`](architecture.md#starting-the-runtime).
The generated module raises 20003 for any of these three statuses. Errors raised by the
VBA wrapper before calling the DLL have no stub status.

## Long calls

Excel stops responding until a DLL call returns. From VBA, call the DLL on successive slices.
Set the status bar text and call `DoEvents` between slices so Excel can process messages.

Save the `doubleTable` example below as `slices.nim` and
[build it](guide/getting-started.md#build-the-dll) with `-o:Slices.dll`. Import `Slices.bas`,
then enter `?Slices_SelfCheck` in the Immediate window. It prints a line beginning with
`ok, nimvba`. With numbers in A1:D1000 on the first sheet, this macro writes their doubles to
F1:I1000 in batches of 100 rows.

```vba
Sub DoubleInSlices()
    Dim sheet As Worksheet, first As Long, inputRows As Range
    Set sheet = ThisWorkbook.Worksheets(1)
    On Error GoTo Failed
    For first = 1 To 1000 Step 100
        Set inputRows = sheet.Cells(first, 1).Resize(100, 4)
        sheet.Cells(first, 6).Resize(100, 4).Value2 = Slices.doubleTable(inputRows.Value2, 1)
        Application.StatusBar = "Doubled " & (first + 99) & " of 1000 rows"
        DoEvents
    Next first
    Application.StatusBar = False
    Exit Sub
Failed:
    Dim description As String
    description = Err.Description
    Application.StatusBar = False
    MsgBox description
End Sub
```

## Threads inside one call

An export may start Nim workers with `std/typedthreads`. Join every worker before
returning. Office waits for the call, and nimvba catches exceptions on the export's own
thread.

- An exception or `Defect` that leaves a worker ends Office at once, with the workbook
  unsaved. Wrap the whole worker body in `try` and `except Exception`. Save the
  message in the job and raise it from the export after joining.
- For an expected error, write the message into the job without raising in the worker.
- With Nim 2.4.4, `joinThread` leaves one Windows handle per worker until Office closes.
  A worker that caught an exception leaves at least 16 KB of memory. Use workers for a
  large job in one call. A function used in thousands of cells would start new workers
  on every recalculation and can build up millions of handles.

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

## What nobody can catch

An unhandled exception in top-level start-up code ends Office. Load files and settings
inside an exported proc so its stub can turn a failure into a VBA error.

A failed Nim memory allocation ends Office. Check sizes from cells before allocating and
process large inputs in slices.

A nil dereference without a check, a stack overflow, or `quit()` can give a wrong result
or end Office before the stub can answer. Check references before dereferencing, bound
recursion or use a loop, and raise a catchable exception instead of calling `quit()`.

## Common mistakes

| Wrong form | Right form | Message |
|---|---|---|
| Export `values: openArray[float]` or `count: uint32`. | Take `values: seq[float]` or `count: int64`. | `parameter 'values' has type openArray[float]` or `parameter 'count' has type uint32` |
| Export `amount: var float64`, or pass a Range to a write-back parameter. | Return the new number. For [write-back](guide/write-back.md), use a `var seq[T]`, `var seq[seq[T]]` or `var Cell` parameter. In VBA, assign the Range's `.Value2` to a Variant variable and pass that variable. | `var is supported on a seq[T], seq[seq[T]] or Cell parameter` or `is changed in place; pass a Variant variable, not a Range (v = Range(...).Value2)` |
| Set the default with a constant name, as in `amount: float64 = Rate`. | Put the literal in the signature, as in `amount: float64 = 2.0`. | `a default must be a literal: a number, true, false or a string` |
| Name a worksheet function `LEFT` or an export `A1`. | Use a name such as `leftPart` or `firstAmount`. | `in a cell Excel would use its own function of that name; rename the proc` or `'A1' is a cell reference in Excel; rename the proc` |
| Build a DLL with `-d:danger`. | Build with `-d:release` to keep the required checks. | `overflowChecks is off at this proc` |
| Copy the new `MyTool.dll` after changing `wordCount`'s signature, leaving the old module in the workbook. | Remove the old module and import the `.bas` built with the new DLL. | `MyTool.bas does not match MyTool.dll (wordCount changed or is missing). Import the MyTool.bas built with this DLL.` |
| Pass a range with an empty or text cell to a number table such as `doubleTable`'s `seq[seq[float64]]`. | Take `seq[seq[Cell]]` and handle each kind, or use [`vbaMap`](guide/worksheet.md#which-pragma) with a `Cell` parameter for work on each cell. | `row 1, column 1 holds Empty, expected a number` or `row 1, column 1 holds text, expected a number` |
| The cell shows `#VALUE!`; the module raises the message on the right, because a `{.vbaExport.}` function such as `doubleTable` is in the cell. | Call it from VBA, or mark a function intended for cells with `{.vbaFormula.}`. | `doubleTable cannot be used in a cell: it is not marked vbaFormula` |
