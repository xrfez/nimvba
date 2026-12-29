## Under Wine: one host thread calls a DLL whose exports start and join Nim workers.
## Skipping each slice's last row fails the first cell check. Removing either input check
## gives status 0, expected 2. Raising unconditionally after the join fails the first
## square root. Letting the uncaught worker return gives child exit 42. Leaving a worker
## parked on the thousandth table call gives two live threads instead of one.
import std/[assertions, dynlib, os, osproc, streams, strutils, widestrs]
import winim/inc/[objbase, windef]
from winim/inc/tlhelp32 import
  CreateToolhelp32Snapshot, Thread32First, Thread32Next, THREADENTRY32,
  TH32CS_SNAPTHREAD
from winim/inc/winbase import
  CloseHandle, GetCurrentProcessId, GetLastError, GetModuleHandleW,
  INVALID_HANDLE_VALUE, SEM_FAILCRITICALERRORS, SEM_NOGPFAULTERRORBOX, SetErrorMode
from winim/inc/winerror import ERROR_NO_MORE_FILES
from nimvba/cell import numberCell
import formhelp

const
  releaseDll = buildFixture("threadsfixture.nim", "threadsrelease", "-d:release")
  releaseManifest = staticRead(outDir & "/threadsrelease.json")
  debugDll = buildFixture("threadsfixture.nim", "threadsdebug", "--skipParentCfg")
  debugManifest = staticRead(outDir & "/threadsdebug.json")
  RootError = "square root needs a non-negative number"
  Expected = [
    [2.0, -1.0, 6.0],
    [8.0, 10.0, 0.0],
    [14.0, 16.0, 18.0],
    [20.0, 22.0, 24.0],
    [26.0, 28.0, 30.0],
  ]

type DoubleTable = proc(rows: ptr VARIANT, workers: int32, r: Out): Status {.stdcall.}

proc threadCount(): int =
  let snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPTHREAD, 0)
  doAssert snapshot != INVALID_HANDLE_VALUE,
    "thread snapshot failed: " & $GetLastError()
  defer:
    discard CloseHandle(snapshot)
  var entry = THREADENTRY32(dwSize: DWORD(sizeof(THREADENTRY32)))
  doAssert Thread32First(snapshot, addr entry) != 0, "first thread: " & $GetLastError()
  let pid = GetCurrentProcessId()
  while true:
    if entry.th32OwnerProcessID == pid:
      inc result
    entry.dwSize = DWORD(sizeof(THREADENTRY32))
    if Thread32Next(snapshot, addr entry) == 0:
      doAssert GetLastError() == ERROR_NO_MORE_FILES, "thread enumeration failed"
      break

proc checkCalls(f: Fixture, rows: var VARIANT) =
  let sqrtOnThread =
    load[proc(value: float64, r: Out): Status {.stdcall.}](f, "sqrtOnThread")
  let doubleTable = load[DoubleTable](f, "doubleTable")
  var r: VARIANT
  defer:
    clear(r)
  doAssert sqrtOnThread(9.0, addr r) == 0 and r.vt == VT_R8 and r.dblVal == 3.0,
    "worker computed the square root"
  clear(r)
  expectFail(sqrtOnThread(-1.0, addr r), r, 2, "sqrtOnThread: " & RootError)
  doAssert sqrtOnThread(16.0, addr r) == 0 and r.vt == VT_R8 and r.dblVal == 4.0,
    "the next call after a caught worker error succeeded"
  clear(r)

  expectFail(
    doubleTable(addr rows, 0, addr r), r, 2, "doubleTable: workers must be positive"
  )
  doAssert doubleTable(addr rows, 4, addr r) == 0, "four-worker call succeeded"
  doAssert dims(r) == @[5, 3], "four workers returned a 5 by 3 table"
  let parallel = cellsOf(r)
  for i, row in Expected:
    for j, value in row:
      doAssert sameCell(parallel[i][j], numberCell(value)),
        "four workers doubled row " & $(i + 1) & ", column " & $(j + 1)
  clear(r)
  doAssert doubleTable(addr rows, 1, addr r) == 0, "one-worker call succeeded"
  doAssert sameCells(cellsOf(r), parallel),
    "one and four workers returned the same table"

proc checkFixture(dll, manifest: string) =
  var rows = numberGrid(
    @[
      @[1.0, -0.5, 3.0],
      @[4.0, 5.0, 0.0],
      @[7.0, 8.0, 9.0],
      @[10.0, 11.0, 12.0],
      @[13.0, 14.0, 15.0],
    ]
  )
  defer:
    clear(rows)
  let basename = newWideCString(dll)
  let baseline = threadCount()
  for visit in 1 .. 2:
    let f = openFixture(getAppDir() / dll, manifest)
    defer:
      # This is the FreeLibrary step in the generated <Name>_Unload.
      unloadLib(f.lib)
      doAssert GetModuleHandleW(cast[LPCWSTR](WideCString(basename))) == 0,
        dll & " was unloaded"
    checkCalls(f, rows)
    let afterCalls = threadCount()
    doAssert afterCalls == baseline,
      dll & " left threads after a call: " & $afterCalls & ", expected " & $baseline
    if visit == 1:
      let doubleTable = load[DoubleTable](f, "doubleTable")
      var r: VARIANT
      defer:
        clear(r)
      for i in 1 .. 1000:
        doAssert doubleTable(addr rows, 4, addr r) == 0, "table call " & $i
        clear(r)
      let afterLoop = threadCount()
      doAssert afterLoop == baseline,
        dll & " left threads after 1000 calls: " & $afterLoop & ", expected " & $baseline

proc checkChild(dll: string) =
  let p = startProcess(getAppFilename(), args = [dll], options = {poStdErrToStdOut})
  defer:
    close(p)
  let code = p.waitForExit(15_000)
  doAssert code == 1, dll & " uncaught worker error exited " & $code & ", expected 1"
  let output = p.outputStream.readAll()
  doAssert ("unhandled exception: " & RootError & " [ValueError]") in output, output

proc runUncaught(dll, manifest: string) =
  discard SetErrorMode(SEM_FAILCRITICALERRORS or SEM_NOGPFAULTERRORBOX)
  let f = openFixture(getAppDir() / dll, manifest)
  let uncaughtWorkerError =
    load[proc(r: Out): Status {.stdcall.}](f, "uncaughtWorkerError")
  var r: VARIANT
  discard uncaughtWorkerError(addr r)
  quit(42) # The export returned instead of ending the process.

for (dll, manifest) in [(releaseDll, releaseManifest), (debugDll, debugManifest)]:
  if paramCount() == 0:
    checkFixture(dll, manifest)
    checkChild(dll)
  elif paramStr(1) == dll:
    runUncaught(dll, manifest)
