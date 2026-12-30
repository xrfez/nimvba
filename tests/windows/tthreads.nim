## Under Wine: run the Windows DLL worker tests on Linux as well as on Windows.
## 1. One and four workers give the same table in release and debug.
## 2. A reported error and an IndexDefect give status 2 and a message. The next call works.
## 3. An uncaught exception in a worker ends the child process with exit code 1.
## 4. Zero live threads that started in the DLL remain after a call or 1,000 four-worker calls.
##    A thread belongs to the DLL when its Win32 start address lies in the loaded image.
## 5. Those calls leave 4,000 more ended worker handles, identified by the same address.
##    An unreadable start address bounds how much the handle count can differ.
##    Under Wine, 2,000 reported errors grow committed memory by at most 1 MB from the
##    reading after the first 200.
## 6. A failed third start returns status 2 only after both workers have ended.
##
## Closing each handle after the join leaves zero more handles. Moving the joins out of
## finally skips both joins on the failed third start.
## Skipping each slice's last row fails the first cell check. Removing either input check
## gives status 0, expected 2. Raising unconditionally after the join fails the first
## square root. Letting the uncaught worker return gives child exit 42. Leaving a worker
## parked gives one live thread with the DLL's name, while a parked host thread gives zero.
## Under Wine, raising the domain error in the worker grows the process by 7 MB, at most
## 1 MB expected. Without `reportTo` in either worker, or with `except CatchableError` in it,
## the planted IndexDefect ends the test. Without either check of `failed` after the join,
## the call has status 0.
import std/[assertions, dynlib, os, osproc, streams, strutils, widestrs]
import winim/inc/[objbase, windef]
from winim/inc/tlhelp32 import
  CreateToolhelp32Snapshot, Thread32First, Thread32Next, THREADENTRY32,
  TH32CS_SNAPTHREAD
from winim/inc/winbase import
  CloseHandle, CreateThread, CREATE_SUSPENDED, DuplicateHandle, GetCurrentProcess,
  GetCurrentProcessId, GetLastError, GetModuleHandleExW, GetModuleHandleW,
  GetProcAddress, GetProcessIdOfThread, GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS,
  GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT, INVALID_HANDLE_VALUE, OpenThread,
  ResumeThread, SEM_FAILCRITICALERRORS, SEM_NOGPFAULTERRORBOX, SetErrorMode,
  WaitForSingleObject, WAIT_OBJECT_0
from winim/inc/psapi import
  GetModuleBaseNameW, GetModuleInformation, GetProcessMemoryInfo, MODULEINFO,
  PROCESS_MEMORY_COUNTERS
from winim/inc/winerror import
  ERROR_INVALID_HANDLE, ERROR_INVALID_PARAMETER, ERROR_NO_MORE_FILES, WAIT_TIMEOUT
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
  ThreadQuerySetWin32StartAddress = THREADINFOCLASS(9)
  SystemExtendedHandleInformation = SYSTEM_INFORMATION_CLASS(64)
  ThreadAccess = DWORD(THREAD_QUERY_INFORMATION or SYNCHRONIZE)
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
  SystemHandleEntry = object
    obj: pointer
    processId, handleValue: uint
    grantedAccess: ULONG
    creatorBackTraceIndex, objectTypeIndex: USHORT
    handleAttributes, reserved: ULONG

  SystemHandles = object
    count, reserved: uint
    entries: UncheckedArray[SystemHandleEntry]

  EndedHandles = tuple[known, unknown: int]

static:
  doAssert sizeof(SystemHandleEntry) == 3 * sizeof(uint) + 16
  doAssert offsetOf(SystemHandles, entries) == 2 * sizeof(uint)

proc moduleInfo(f: Fixture): MODULEINFO =
  doAssert GetModuleInformation(
    GetCurrentProcess(), cast[HMODULE](f.lib), addr result, DWORD(sizeof(result))
  ) != 0, "DLL image: " & $GetLastError()

func contains(image: MODULEINFO, address: pointer): bool =
  let start = cast[uint](address)
  let base = cast[uint](image.lpBaseOfDll)
  start >= base and start < base + uint(image.SizeOfImage)

proc startAddress(thread: HANDLE, address: var pointer): NTSTATUS =
  NtQueryInformationThread(
    thread, ThreadQuerySetWin32StartAddress, addr address, ULONG(sizeof(address)), nil
  )

proc running(thread: HANDLE): bool =
  let state = WaitForSingleObject(thread, 0)
  doAssert state == WAIT_OBJECT_0 or state == WAIT_TIMEOUT,
    "thread state: " & $GetLastError()
  state == WAIT_TIMEOUT

proc startModule(address: pointer): string =
  result = "unknown"
  var module: HMODULE
  let flags = DWORD(
    GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS or
      GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT
  )
  if GetModuleHandleExW(flags, cast[LPCWSTR](address), addr module) != 0:
    var name: array[MAX_PATH, WCHAR]
    if GetModuleBaseNameW(GetCurrentProcess(), module, addr name[0], DWORD(name.len)) !=
        0:
      result = $cast[WideCString](addr name[0])

proc threadCount(image: MODULEINFO, dll: string, report: var string): int =
  let snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPTHREAD, 0)
  doAssert snapshot != INVALID_HANDLE_VALUE,
    "thread snapshot failed: " & $GetLastError()
  defer:
    discard CloseHandle(snapshot)
  var entry = THREADENTRY32(dwSize: DWORD(sizeof(THREADENTRY32)))
  doAssert Thread32First(snapshot, addr entry) != 0, "first thread: " & $GetLastError()
  let pid = GetCurrentProcessId()
  var unreadable = false
  while true:
    if entry.th32OwnerProcessID == pid:
      let tid = entry.th32ThreadID
      let thread = OpenThread(ThreadAccess, 0, tid)
      if thread == 0:
        let error = GetLastError()
        # The snapshot may include a thread that has already exited.
        if error != ERROR_INVALID_PARAMETER:
          unreadable = true
          report.add "\nthread " & $tid & " from unknown (OpenThread: " & $error & ")"
      else:
        defer:
          discard CloseHandle(thread)
        let owner = GetProcessIdOfThread(thread)
        # A thread ID from the snapshot may have been reused by another process.
        if owner == pid or owner == 0:
          var address: pointer
          let status = startAddress(thread, address)
          if running(thread):
            let label = "\nthread " & $tid & " from "
            if status < 0:
              unreadable = true
              report.add label & "unknown (start address status " & $status & ")"
            elif address in image:
              inc result
              report.add label & dll
            else:
              report.add label & startModule(address)
    entry.dwSize = DWORD(sizeof(THREADENTRY32))
    if Thread32Next(snapshot, addr entry) == 0:
      doAssert GetLastError() == ERROR_NO_MORE_FILES, "thread enumeration failed"
      break
  doAssert not unreadable, dll & " could not identify all live threads:" & report

proc checkNoWorkers(image: MODULEINFO, dll, phase: string) =
  var report = ""
  let count = threadCount(image, dll, report)
  doAssert count == 0,
    dll & " live worker count " & phase & " was " & $count & ", expected 0:" & report

proc endedThreadHandles(image: MODULEINFO): EndedHandles =
  # Size a complete snapshot so high handle values are included as well.
  var buffer = newSeq[uint](512)
  while true:
    let status = NtQuerySystemInformation(
      SystemExtendedHandleInformation,
      addr buffer[0],
      ULONG(buffer.len * sizeof(uint)),
      nil,
    )
    if status != STATUS_INFO_LENGTH_MISMATCH:
      doAssert status >= 0, "handle snapshot status: " & $status
      break
    buffer.setLen(buffer.len * 2)
  let handles = cast[ptr SystemHandles](addr buffer[0])
  let process = GetCurrentProcess()
  let pid = GetCurrentProcessId()
  for i in 0 ..< int(handles.count):
    let entry = handles.entries[i]
    # CreateThread returns a handle with both query and wait access.
    if entry.processId == uint(pid) and
        (entry.grantedAccess and ThreadAccess) == ThreadAccess:
      var thread: HANDLE
      if DuplicateHandle(
        process,
        cast[HANDLE](entry.handleValue),
        process,
        addr thread,
        0,
        0,
        DUPLICATE_SAME_ACCESS,
      ) != 0:
        defer:
          discard CloseHandle(thread)
        if GetProcessIdOfThread(thread) == pid:
          if not running(thread):
            var address: pointer
            let status = startAddress(thread, address)
            if status < 0 or address == nil:
              inc result.unknown
            elif address in image:
              inc result.known
      else:
        let error = GetLastError()
        doAssert error == ERROR_INVALID_HANDLE,
          "could not duplicate handle " & $entry.handleValue & ": " & $error

proc checkAddedHandles(
    image: MODULEINFO, dll: string, before: EndedHandles, expected: int
) =
  let after = endedThreadHandles(image)
  let added = after.known - before.known
  # Every unreadable ended thread could belong to the DLL, at either snapshot.
  let least = added - before.unknown
  let most = added + after.unknown
  doAssert expected in least .. most,
    dll & " added " & $added & " known ended worker handles (possible " & $least & ".." &
      $most & "), expected " & $expected

proc hostWorker(arg: pointer): DWORD {.stdcall.} =
  0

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
  for visit in 1 .. 2:
    let f = openFixture(getAppDir() / dll, manifest)
    defer:
      # This is the FreeLibrary step in the generated <Name>_Unload.
      unloadLib(f.lib)
      doAssert GetModuleHandleW(cast[LPCWSTR](WideCString(basename))) == 0,
        dll & " was unloaded"
    let image = moduleInfo(f)
    checkCalls(f, rows)
    checkNoWorkers(image, dll, "after a call")
    if visit == 1:
      let doubleTable = load[DoubleTable](f, "doubleTable")
      var r: VARIANT
      defer:
        clear(r)
      let before = endedThreadHandles(image)
      let host = CreateThread(nil, 0, hostWorker, nil, CREATE_SUSPENDED, nil)
      doAssert host != 0, "create host thread: " & $GetLastError()
      defer:
        discard CloseHandle(host)
      try:
        checkNoWorkers(image, dll, "with a parked host thread")
      finally:
        doAssert ResumeThread(host) == 1, "resume host thread: " & $GetLastError()
        doAssert WaitForSingleObject(host, 5000) == WAIT_OBJECT_0,
          "host thread did not exit"
      for i in 1 .. 1000:
        doAssert doubleTable(addr rows, 4, addr r) == 0, "table call " & $i
        clear(r)
      checkNoWorkers(image, dll, "after 1000 calls")
      checkAddedHandles(image, dll, before, 4000)
      # Windows' loader and thread pool can change the process-wide memory reading.
      let ntdll = newWideCString("ntdll.dll")
      if GetProcAddress(
        GetModuleHandleW(cast[LPCWSTR](WideCString(ntdll))),
        cast[LPCSTR]("wine_get_version".cstring),
      ) != nil:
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
  let image = moduleInfo(f)
  let before = endedThreadHandles(image)
  expectFail(
    doubleTable(addr three, 3, addr r), r, 2, "doubleTable: third start failed"
  )
  checkNoWorkers(image, plantedDll, "after the third start failed")
  checkAddedHandles(image, plantedDll, before, 2)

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
