## Under Wine: one host thread calls a DLL whose exports start and join Nim workers.
## We claim only these six results under Wine, nothing beyond them:
## 1. One and four workers give the same table in release and debug.
## 2. A reported error and an IndexDefect give status 2 and a message. The next call works.
## 3. An uncaught exception in a worker ends the child process with exit code 1.
## 4. After 1,000 four-worker calls the live thread count is unchanged.
## 5. Those calls leave 4,000 more handles of ended threads. Over 2,000 reported errors,
##    committed memory grows by at most 1 MB from the reading after the first 200.
## 6. A failed third start returns status 2 only after both workers have ended.
##
## Closing each handle after the join leaves zero more handles. Moving the joins out of
## finally skips both joins on the failed third start.
## Skipping each slice's last row fails the first cell check. Removing either input check
## gives status 0, expected 2. Raising unconditionally after the join fails the first
## square root. Letting the uncaught worker return gives child exit 42. Leaving a worker
## parked on the thousandth table call gives two live threads instead of one. Raising the
## domain error in the worker grows the process by 7 MB, at most 1 MB expected. Without
## `reportTo` in either worker, or with `except CatchableError` in it, the planted IndexDefect
## ends the test. Without either check of `failed` after the join, the call has status 0.
import std/[assertions, dynlib, os, osproc, streams, strutils, widestrs]
import winim/inc/[objbase, windef]
from winim/inc/tlhelp32 import
  CreateToolhelp32Snapshot, Thread32First, Thread32Next, THREADENTRY32,
  TH32CS_SNAPTHREAD
from winim/inc/winbase import
  CloseHandle, GetCurrentProcess, GetCurrentProcessId, GetLastError, GetModuleHandleW,
  GetThreadId, GetExitCodeThread, STILL_ACTIVE, INVALID_HANDLE_VALUE,
  SEM_FAILCRITICALERRORS, SEM_NOGPFAULTERRORBOX, SetErrorMode
from winim/inc/psapi import GetProcessMemoryInfo, PROCESS_MEMORY_COUNTERS
from winim/inc/winerror import ERROR_NO_MORE_FILES
from nimvba/cell import numberCell
import formhelp

proc buildPlanted(): string {.compileTime.} =
  ## The fixture with a bug in each worker: one takes every table to be 3 wide, the other
  ## looks the root up in a table of two. Fail the third start and count actual joins
  ## so even a worker that finishes before the failure cannot hide a missing join.
  const probe = """
  var first, started = 0
  var joined = 0
  template startWorker(t, fn, arg: untyped) =
    if started == 2:
      raise newException(ResourceExhaustedError, "third start failed")
    createThread(t, fn, arg)
  template joinWorker(t: untyped) =
    joinThread(t)
    inc joined
  defer:
    doAssert joined == started, "joined " & $joined & " of " & $started
"""
  var source = staticRead("workerfixture.nim")
  for (code, bug) in [
    ("0 ..< job.source[][row].len", "0 ..< 3"),
    ("  var first, started = 0", probe),
    ("createThread(threads[i]", "startWorker(threads[i]"),
    ("joinThread(threads[i])", "joinWorker(threads[i])"),
    ("sqrt(job.value)", "[0.0, 1.0][int(job.value)]"),
  ]:
    doAssert source.count(code) == 1, "the fixture has one " & code
    source = source.replace(code, bug)
  let path = outDir & "/threadsplanted.nim"
  writeFile(path, source)
  buildFixture(path, "threadsplanted", "-d:release")

const
  releaseDll = buildFixture("workerfixture.nim", "threadsrelease", "-d:release")
  releaseManifest = staticRead(outDir & "/threadsrelease.json")
  debugDll = buildFixture("workerfixture.nim", "threadsdebug", "--skipParentCfg")
  debugManifest = staticRead(outDir & "/threadsdebug.json")
  plantedDll = buildPlanted()
  plantedManifest = staticRead(outDir & "/threadsplanted.json")
  RootError = "square root needs a non-negative number"
  MemoryMargin = 1024 * 1024 # Raising in the worker instead grows by 7 MB under Wine.
  Expected = [
    [2.0, -1.0, 6.0],
    [8.0, 10.0, 0.0],
    [14.0, 16.0, 18.0],
    [20.0, 22.0, 24.0],
    [26.0, 28.0, 30.0],
  ]

type
  DoubleTable = proc(rows: ptr VARIANT, workers: int32, r: Out): Status {.stdcall.}
  SqrtOnThread = proc(value: float64, r: Out): Status {.stdcall.}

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

proc endedThreadHandles(): int =
  # Wine assigns handles in steps of four. Both builds together start just over
  # 12,000 workers in this process, so scan 16,384 slots.
  for handle in countup(4, 65536, 4):
    if GetThreadId(handle) != 0:
      var code: DWORD
      doAssert GetExitCodeThread(handle, addr code) != 0,
        "thread exit code: " & $GetLastError()
      if code != STILL_ACTIVE:
        inc result

proc memoryUsed(): int =
  ## Bytes of memory this process has committed.
  var counters = PROCESS_MEMORY_COUNTERS(cb: DWORD(sizeof(PROCESS_MEMORY_COUNTERS)))
  doAssert GetProcessMemoryInfo(GetCurrentProcess(), addr counters, counters.cb) != 0,
    "process memory: " & $GetLastError()
  int(counters.PagefileUsage)

proc checkErrorMemory(f: Fixture, dll: string) =
  let sqrtOnThread = load[SqrtOnThread](f, "sqrtOnThread")
  var r: VARIANT
  defer:
    clear(r)
  var settled = 0
  for i in 1 .. 2000:
    expectFail(sqrtOnThread(-1.0, addr r), r, 2, "sqrtOnThread: " & RootError)
    if i == 200:
      settled = memoryUsed()
  let growth = memoryUsed() - settled
  doAssert growth <= MemoryMargin,
    dll & " grew by " & $growth & " bytes over 1800 reported errors, at most " &
      $MemoryMargin & " expected"

proc checkCalls(f: Fixture, rows: var VARIANT) =
  let sqrtOnThread = load[SqrtOnThread](f, "sqrtOnThread")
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
      let before = endedThreadHandles()
      for i in 1 .. 1000:
        doAssert doubleTable(addr rows, 4, addr r) == 0, "table call " & $i
        clear(r)
      let afterLoop = threadCount()
      doAssert afterLoop == baseline,
        dll & " left threads after 1000 calls: " & $afterLoop & ", expected " & $baseline
      let added = endedThreadHandles() - before
      doAssert added == 4000,
        dll & " left " & $added & " more handles of ended threads, expected 4000" & (
          if added < 4000:
          ". Nim now closes the handle. Remove the sentence from the README."
          else: ""
        )
      checkErrorMemory(f, dll)

proc checkPlanted() =
  ## A bug in a worker is an ordinary error of its call, and the next call works.
  let f = openFixture(getAppDir() / plantedDll, plantedManifest)
  defer:
    unloadLib(f.lib)
  let doubleTable = load[DoubleTable](f, "doubleTable")
  var three = numberGrid(@[@[1.0, 2.0, 3.0], @[4.0, 5.0, 6.0], @[7.0, 8.0, 9.0]])
  var narrow = numberGrid(@[@[1.0, 2.0], @[3.0, 4.0]])
  var wide = numberGrid(@[@[1.0, 2.0, 3.0]])
  var r: VARIANT
  defer:
    clear(three)
    clear(narrow)
    clear(wide)
    clear(r)
  let before = endedThreadHandles()
  expectFail(
    doubleTable(addr three, 3, addr r), r, 2, "doubleTable: third start failed"
  )
  doAssert endedThreadHandles() - before == 2,
    "both workers ended before the error returned"

  expectFail(
    doubleTable(addr narrow, 2, addr r), r, 2, "doubleTable: index 2 not in 0 .. 1"
  )
  doAssert doubleTable(addr wide, 2, addr r) == 0,
    "the next call after a worker's IndexDefect succeeded"
  doAssert sameCell(cellsOf(r)[0][2], numberCell(6.0)), "and doubled the last cell"
  clear(r)

  let sqrtOnThread = load[SqrtOnThread](f, "sqrtOnThread")
  expectFail(sqrtOnThread(4.0, addr r), r, 2, "sqrtOnThread: index 4 not in 0 .. 1")
  doAssert sqrtOnThread(1.0, addr r) == 0 and r.dblVal == 1.0,
    "the next square root after a worker's IndexDefect succeeded"

proc checkChild(dll: string) =
  let p = startProcess(getAppFilename(), args = [dll], options = {poStdErrToStdOut})
  defer:
    close(p)
  let code = p.waitForExit(15_000)
  doAssert code == 1, dll & " uncaught worker error exited " & $code & ", expected 1"
  let output = p.outputStream.readAll()
  doAssert ("unhandled exception: no worker caught this [ValueError]") in output, output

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
if paramCount() == 0:
  checkPlanted()
