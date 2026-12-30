## Under Wine: nimvbacheck is a Windows program that loads and calls a Windows DLL.
## Builds tools/nimvbacheck.nim and checkfixture.nim (as CheckLib.dll), then runs each
## command of the tool against the hand-written files under fixtures/check/ and checks its
## JSON output and exit code.
## A manifest that omits `cell` is refused, exit 2, with the same text as a non-boolean,
## on the report, on `--bas` and on `call`. Saw fail first: with the missing-field check
## removed, `cellRequired` got exit 0, expected 2, and NoCell.json was ok.
## An error whose code has Excel's base (0x800A0000) prints as {"error":n}, 2041
## included: that is CVErr(2041). Any other code prints as {"scode":N}, never a bare number.
## Saw fail first: with the bare-number output, scode 2042 printed 2042; with the
## Excel-base check removed, `{"error": -7}` printed {"error":65529}.
## Saw fail first: before the tool existed it did not build. Dropping the machine check
## accepts the 32-bit header; dropping the IMAGE_FILE_DLL check accepts the tool's own .exe;
## reporting every symbol `ok` misses the stale manifest's addInts. Before `call` existed
## every call was "unexpected argument call"; dropping one of its refusals (count, range,
## kind, ragged or three-level table, error object, UTF-8, a `default` literal) lets that
## call reach the stub. `default: ""` is required; a JSON number in `default` is refused.
## Without the support-symbol rule the `nimvba_about` Declare is "not in CheckLib.json";
## without its DLL lookup a `nimvba_` alias the DLL lacks passes.
## Without the result-kind check a Long left for a Double result, a Boolean for a null
## result and Empty for a Long are status 0, exit 0.
## Before `--bas` existed it was an unknown option; dropping one module check (ASCII, line
## length, LF, CR, VB_Name, alias, missing Declare, the `Lib` filter, a Declare's parameters,
## its `As Long`, a wrapper against `vbaSignature`, the wrapper's result type) misses its
## planted defect or reports kernel32's aliases.
## Before `--usage` existed it was an unknown option; dropping one part of the call scan
## (counts, Optional, ParamArray, `<Module>.`, `<Module>_`, manifest names, strings,
## comments, continuations, `:`/`Then`/`Else`, declarations and shadowing names, named
## arguments, a call in `Dim`/`ReDim` bounds) misses a planted call in CheckLib_Broken.bas
## or reports a good one in CheckLib_Usage.bas. With the call in the tool's own process
## (before the child), a stub's nil write is `access violation 0xC0000005` without the
## DLL's own text, and `quit` reads "the stub called quit"; `--child` and `--timeout` are
## unknown options. A child that accepts any `--child` number runs the command. With the
## lone-surrogate pre-scan `["\\ud800"]` (plain text) is refused; a `writeBack` Long passes
## the manifest and expects `ByRef a As Long`.
## `@file` is parsed as JSON, not read as a UTF-8 argument file.
## An empty `--manifest`, `--bas`, `--usage` or `--timeout` (`--name=`, `--name:` or
## `--name ""`, before or after the DLL, with or without `call`, and `--usage` beside a
## good `--bas`) is a usage error naming the option. Saw fail first: those commands
## exited 0; `--timeout` exited 2 with "not ", not "needs a number of seconds". With the
## empty-value refusal removed, `--manifest= before` exited 0, expected 2.
## With the call in the tool's own process the crash stubs fail: `boom` is "access
## violation", `oleCrash` "the stub called quit", `raised`, `quitPrinting` and `prints`
## are not one JSON object, and `--timeout` is unknown. Without `TerminateProcess` the
## hanging child keeps the test waiting. With the doubled-quote rule always true, the
## defaults `"a"b"` and `"ab""` are accepted.
## Without the job (`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`, assigned before the child
## runs), killing the parent of `call waitForRelease --timeout 40` leaves the child and its
## `nvc*` files, and the suspended cmd.exe that `spawns` starts holds the test's pipe
## open, so the test hangs there. With a `validateUtf8` loop as the replacement, a stub that writes
## `ok\xff\xfe\x80 mid\xed\xa0\x80 end` does not report `ok??? mid??? end`, and the
## tool's output is not UTF-8. Without the strict walk on argument text, an `@file` of
## `\xE0\x81\x81`, `\xED\xA0\x80` or `\xF4\x90\x80\x80` reaches the stub and returns
## status 0. Wine converts the command line, so those bytes are tested as `@file`; the
## same walk checks the command-line text.
## Wine can return 1359 when this test starts the tool, before the tool runs. That start
## is tried at most three times in all, with 400 ms between, the same bound the tool uses
## for its child. Saw fail first: a loop's fourth `nim test tcheck` raised `Internal error`
## from `execCmdEx` on `call badUtf8`. With `validateUtf8` in `utf16`, `call echoCell` on
## the lone low surrogate `["\udc00"]` exits 0 with `"�"`; the strict walk refuses it, exit 1.
## Comparing the result slot's name refuses `nvl_result`; skipping its `ByRef` or type check
## accepts `ByVal x As Variant` or `ByRef x As Long` there; skipping every name accepts a
## renamed parameter.
## Saw fail first: counting and killing by executable name included a concurrent checker.
## Its processes appeared to survive the parent kill, and global cleanup killed its reporter.
## Counting only this test's direct children missed a checker child that outlived its tool:
## with that child left running the descendant count was not zero, and a checker started
## under a parent this test had already stopped was not counted. A process snapshot that
## fails is not zero processes; the test stops with that error instead of reporting them gone.
## Saw fail first: without the creation-time comparison, reusedParentPid counts an older checker.
## Without registration in startTool, outlivedChild finds zero children. Without snapshot
## validation in toolChildren, badSnapshot counts an invalid snapshot as zero processes.
## Without the missing-time check, unknownParentTime attributes a child to an unverified parent.
## Saw fail first: widening winim's signed low word directly to uint64 made creationTimeRollover
## count zero descendants when the low word wrapped.
import std/[assertions, json, os, osproc, streams, strutils, tempfiles, widestrs]
import ../../tools/nimvbacheck/[retry, variantjson]
from nimvba/cell import errNull, errDiv0, errValue, errRef, errName, errNum, errNA
import checkhelp
from winim/inc/objbase import VARIANT, VT_ERROR, `vt=`, `scode=`
from winim/inc/windef import
  DWORD, DWORD_PTR, FALSE, FILETIME, HANDLE, LPCCH, LPWSTR, PROCESS_CREATE_PROCESS,
  PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_TERMINATE, SIZE_T, SYNCHRONIZE
from winim/inc/winbase import
  CloseHandle, CREATE_SUSPENDED, CreateProcessW, DeleteProcThreadAttributeList,
  EXTENDED_STARTUPINFO_PRESENT, GetCurrentProcess, GetCurrentProcessId, GetLastError,
  GetProcessTimes, InitializeProcThreadAttributeList, INVALID_HANDLE_VALUE,
  LPPROC_THREAD_ATTRIBUTE_LIST, LPSTARTUPINFOW, OpenProcess, PeekNamedPipe,
  PROCESS_INFORMATION, PROC_THREAD_ATTRIBUTE_PARENT_PROCESS, ReadFile, STARTUPINFOEXW,
  TerminateProcess, UpdateProcThreadAttribute, WaitForSingleObject, WAIT_OBJECT_0
from winim/inc/winnls import CP_UTF8, MB_ERR_INVALID_CHARS, MultiByteToWideChar
from winim/inc/tlhelp32 import
  CreateToolhelp32Snapshot, PROCESSENTRY32W, Process32FirstW, Process32NextW,
  TH32CS_SNAPPROCESS

const fixtures = root & "/tests/windows/fixtures/check/"

const
  toolExe = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  checkDll = build("tests/windows/checkfixture.nim", "CheckLib.dll", "--app:lib")
  manifestText = staticRead(fixtures & "CheckLib.json")
  basText = staticRead(fixtures & "CheckLib.bas")
  usageText = staticRead(fixtures & "CheckLib_Usage.bas")
  brokenText = staticRead(fixtures & "CheckLib_Broken.bas")

type ProcessRow = tuple[pid, parent: DWORD, created: uint64]

var startedByTest: seq[ProcessRow] = @[]
var heldProcesses: seq[HANDLE] = @[]

proc fileTimeTicks(time: FILETIME): uint64 =
  ## Winim's DWORD is signed. Widen the low word as unsigned so it cannot overwrite the high word.
  (uint64(time.dwHighDateTime) shl 32) or uint64(uint32(time.dwLowDateTime))

proc creationTime(h: HANDLE): uint64 =
  ## Returns the creation FILETIME, or zero when the process cannot be queried.
  var created, exited, kernel, user: FILETIME
  if GetProcessTimes(h, addr created, addr exited, addr kernel, addr user) != 0:
    result = fileTimeTicks(created)

proc rememberStarted(pid: DWORD) =
  ## Holds `pid` so Windows cannot reuse it, and records a checker this test started.
  let h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid)
  let err = GetLastError()
  doAssert h != 0,
    "could not hold process " & $pid & ": error " & $err & ", " &
      osErrorMsg(OSErrorCode(err)).strip
  heldProcesses.add h
  startedByTest.add (pid, GetCurrentProcessId(), creationTime(h))

proc releaseStarted() =
  ## Closes the handles that kept started process ids from being reused.
  for h in heldProcesses:
    discard CloseHandle(h)
  heldProcesses.setLen(0)
  startedByTest.setLen(0)

proc pipeAvailable(h: HANDLE): string =
  ## Bytes already in a pipe. Does not wait for a child that inherited the write end.
  result = ""
  var avail: DWORD = 0
  if PeekNamedPipe(h, nil, 0, nil, addr avail, nil) != 0 and avail > 0:
    result = newString(int(avail))
    var got: DWORD = 0
    if ReadFile(h, addr result[0], avail, addr got, nil) != 0:
      result.setLen(int(got))
    else:
      result.setLen(0)

proc startTool(args: openArray[string]): Process =
  ## Starts and registers a checker before handing it to the caller.
  result = nil
  for attempt in 1 .. startAttempts:
    try:
      result = startProcess(getAppDir() / toolExe, args = @args, options = {poUsePath})
      break
    except OSError as e:
      if e.errorCode != int32(errorInternalError) or attempt == startAttempts:
        raise
      stderr.writeLine getAppFilename().splitFile.name &
        ": start of the tool retried after error 1359 (attempt " & $attempt & ")"
      sleep(startRetryPauseMs)
  doAssert result != nil, "the tool did not start"
  rememberStarted(DWORD(result.processID))

proc run(args: varargs[string]): Outcome =
  ## Reads one JSON object. An inherited output pipe does not keep this waiting after exit.
  let p = startTool(args)
  var output = ""
  var code = -1
  while code == -1:
    output.add pipeAvailable(HANDLE(p.outputHandle))
    discard pipeAvailable(HANDLE(p.errorHandle))
    code = peekExitCode(p)
    if code == -1:
      sleep(10)
  output.add pipeAvailable(HANDLE(p.outputHandle))
  close(p)
  var cmd = toolExe
  for a in args:
    cmd.add " "
    cmd.add a
  let j =
    try:
      parseJson(output)
    except JsonParsingError:
      raiseAssert "not one JSON object from " & cmd & ":\n" & output
  doAssert j.kind == JObject, cmd & ": " & output
  Outcome(code: code, text: output, json: j)

proc isUtf8(s: string): bool =
  ## Whether Windows' strict decoder takes `s`, which is not empty.
  MultiByteToWideChar(
    CP_UTF8, MB_ERR_INVALID_CHARS, cast[LPCCH](addr s[0]), int32(s.len), nil, 0
  ) > 0

proc refuseBadSnapshot(snap: HANDLE, err: DWORD) =
  ## A snapshot that was not taken is a failure, not an empty process list.
  doAssert snap != INVALID_HANDLE_VALUE,
    "CreateToolhelp32Snapshot failed: error " & $err & ", " &
      osErrorMsg(OSErrorCode(err)).strip

proc countDescendants(live, started: openArray[ProcessRow], root: ProcessRow): int =
  ## Walks a checker snapshot, including recorded parents that have already exited.
  for item in live:
    if item.pid != root.pid:
      var child = item
      for step in 0 ..< 32:
        var parent: ProcessRow
        if child.parent == root.pid:
          parent = root
        else:
          for row in live:
            if row.pid == child.parent:
              parent = row
              break
          if parent.pid == 0:
            for row in started:
              if row.pid == child.parent:
                parent = row
                break
        if parent.created == 0 or child.created < parent.created:
          break
        if parent.pid == root.pid:
          inc result
          break
        child = parent

proc toolChildren(parentId: DWORD, snap: HANDLE, snapError: DWORD): int =
  ## Counts checker descendants of a test-owned process using the supplied snapshot.
  refuseBadSnapshot(snap, snapError)
  defer:
    discard CloseHandle(snap)
  var e = PROCESSENTRY32W(dwSize: DWORD(sizeof(PROCESSENTRY32W)))
  var live: seq[ProcessRow] = @[]
  var more = Process32FirstW(snap, addr e) != 0
  while more:
    if cmpIgnoreCase($cast[WideCString](addr e.szExeFile[0]), toolExe) == 0:
      let h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, e.th32ProcessID)
      if h != 0:
        let created = creationTime(h)
        discard CloseHandle(h)
        live.add (e.th32ProcessID, e.th32ParentProcessID, created)
    more = Process32NextW(snap, addr e) != 0

  var parent: ProcessRow
  if parentId == GetCurrentProcessId():
    parent = (parentId, 0.DWORD, creationTime(GetCurrentProcess()))
  else:
    for row in startedByTest:
      if row.pid == parentId:
        parent = row
        break
  countDescendants(live, startedByTest, parent)

proc toolChildren(parentId: DWORD): int =
  let snap = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
  let snapError = GetLastError()
  toolChildren(parentId, snap, snapError)

proc countOutlivedChild(parent: Process, temp: string) =
  ## Starts a suspended checker under the running fixture and counts it after the fixture exits.
  let exe = quoteShellWindows(getAppDir() / toolExe)
  var parentHandle = OpenProcess(PROCESS_CREATE_PROCESS, FALSE, DWORD(parent.processID))
  defer:
    if parentHandle != 0:
      discard CloseHandle(parentHandle)
  var childPi: PROCESS_INFORMATION
  var attrSize: SIZE_T = 0
  discard InitializeProcThreadAttributeList(nil, 1, 0, addr attrSize)
  doAssert attrSize > 0, "no process attribute list"
  var attrBuf = newString(int(attrSize))
  let attrs = cast[LPPROC_THREAD_ATTRIBUTE_LIST](addr attrBuf[0])
  let inited = InitializeProcThreadAttributeList(attrs, 1, 0, addr attrSize)
  let initErr = GetLastError()
  doAssert inited != 0,
    "could not prepare a parent process: error " & $initErr & ", " &
      osErrorMsg(OSErrorCode(initErr)).strip
  defer:
    DeleteProcThreadAttributeList(attrs)
  let updated = UpdateProcThreadAttribute(
    attrs,
    0,
    DWORD_PTR(PROC_THREAD_ATTRIBUTE_PARENT_PROCESS),
    addr parentHandle,
    SIZE_T(sizeof(HANDLE)),
    nil,
    nil,
  )
  let updateErr = GetLastError()
  doAssert updated != 0,
    "could not set the parent process: error " & $updateErr & ", " &
      osErrorMsg(OSErrorCode(updateErr)).strip
  var siex: STARTUPINFOEXW
  siex.StartupInfo.cb = DWORD(sizeof(STARTUPINFOEXW))
  siex.lpAttributeList = attrs
  let childCmd = newWideCString(exe)
  let flags = DWORD(CREATE_SUSPENDED or EXTENDED_STARTUPINFO_PRESENT)
  let childStarted = CreateProcessW(
    nil,
    cast[LPWSTR](toWideCString(childCmd)),
    nil,
    nil,
    FALSE,
    flags,
    nil,
    nil,
    cast[LPSTARTUPINFOW](addr siex),
    addr childPi,
  )
  let childErr = GetLastError()
  doAssert childStarted != 0,
    "could not start a checker under a stopped parent: error " & $childErr & ", " &
      osErrorMsg(OSErrorCode(childErr)).strip
  defer:
    discard TerminateProcess(childPi.hProcess, 1)
    discard WaitForSingleObject(childPi.hProcess, 5000)
    discard CloseHandle(childPi.hThread)
    discard CloseHandle(childPi.hProcess)
  writeFile(temp / "release", "")
  doAssert waitForExit(parent, 5000) == 0,
    "the checker parent did not exit successfully"
  let left = toolChildren(GetCurrentProcessId())
  doAssert left == 1, "a checker child that outlived its tool was not counted: " & $left

proc main() =
  defer:
    releaseStarted()
  block badSnapshot:
    var cause = ""
    try:
      discard toolChildren(GetCurrentProcessId(), INVALID_HANDLE_VALUE, 6)
    except AssertionDefect as e:
      cause = e.msg
    doAssert "CreateToolhelp32Snapshot failed: error 6" in cause,
      "a failed snapshot counted as no processes"
  block reusedParentPid:
    let root: ProcessRow = (100.DWORD, 0.DWORD, 10'u64)
    let parent: ProcessRow = (200.DWORD, root.pid, 30'u64)
    let foreign: ProcessRow = (300.DWORD, parent.pid, 20'u64)
    for liveParent in [false, true]:
      let live =
        if liveParent:
          @[parent, foreign]
        else:
          @[foreign]
      let started =
        if liveParent:
          @[]
        else:
          @[parent]
      let count = countDescendants(live, started, root)
      let expected = ord(liveParent)
      doAssert count == expected,
        "an older checker was counted under a reused parent PID: " & $count &
          ", expected " & $expected
  block creationTimeRollover:
    let before = fileTimeTicks(FILETIME(dwHighDateTime: 1, dwLowDateTime: -1))
    let after = fileTimeTicks(FILETIME(dwHighDateTime: 2))
    let root: ProcessRow = (100.DWORD, 0.DWORD, before)
    for created in [before, after]:
      let parent: ProcessRow = (200.DWORD, root.pid, created)
      let child: ProcessRow = (300.DWORD, parent.pid, after)
      let count = countDescendants([child], [parent], root)
      doAssert count == 1,
        "lost a checker across a FILETIME low word rollover: " & $count
  block unknownParentTime:
    let root: ProcessRow = (100.DWORD, 0.DWORD, 0'u64)
    let child: ProcessRow = (200.DWORD, root.pid, 20'u64)
    let count = countDescendants([child], [], root)
    doAssert count == 0,
      "a checker was counted without its parent's creation time: " & $count
  let dir = getAppDir()
  let dll = dir / checkDll
  writeFile(dir / "CheckLib.json", manifestText)
  let work = dir / "work"
  createDir(work)

  block goodDll:
    let o = run(dll)
    doAssert o.code == 0 and o.json["ok"].getBool, $o.json
    var names: seq[string]
    for e in o.json["exports"]:
      doAssert e["status"].getStr == "ok", $e
      doAssert e["cell"].getBool, $e
      names.add e["name"].getStr
    doAssert names ==
      @[
        "greet", "addInts", "mix", "isOn", "touch", "echoCell", "describe",
        "doubleTable", "negate",
      ], $names

  block thirtyTwoBit:
    # A DOS header pointing at a PE header for machine 0x014c (x86) with a PE32 magic.
    var header = newString(128)
    header[0] = 'M'
    header[1] = 'Z'
    header[0x3c] = char(64)
    header[64 .. 67] = "PE\0\0"
    header[68] = char(0x4c)
    header[69] = char(0x01)
    header[64 + 24] = char(0x0b)
    header[64 + 25] = char(0x01)
    let old = work / "Old32.dll"
    writeFile(old, header)
    run(old).expectError(
      1,
      old & " is a 32-bit x86 PE file (machine 0x014c); expected a " & "64-bit x64 DLL",
    )
    header[68] = char(0x64)
    header[69] = char(0x86)
    let pe32 = work / "Pe32.dll"
    writeFile(pe32, header)
    run(pe32).expectError(
      1, pe32 & " is an x64 PE file without a PE32+ optional header"
    )
    header[64] = 'N'
    let noPe = work / "NoPe.dll"
    writeFile(noPe, header)
    run(noPe).expectError(1, noPe & " is not a Windows DLL: it has no PE header")

  block notPe:
    let text = work / "Notes.dll"
    writeFile(text, repeat("Not a DLL, only text. ", 10))
    run(text).expectError(
      1, text & " is not a Windows DLL: it does not start with the MZ"
    )

  block programNotDll:
    let exe = dir / toolExe
    run(exe).expectError(1, exe & " is a 64-bit Windows program, not a DLL")

  block missingSymbol:
    let stale = work / "Stale.json"
    writeFile(stale, manifestText.replace("addInts_1a011fbc", "addInts_00000000"))
    let o = run(dll, "--manifest", stale)
    o.expectError(
      1, dll & " has no symbol addInts_00000000 for export addInts listed in " & stale
    )
    doAssert o.json["errors"][0]["export"].getStr == "addInts"
    let c = run(dll, "--manifest", stale, "call", "addInts", "[1, 2]")
    doAssert c.code == 1 and "status" notin c.json, $c.json
    doAssert (
      dll & " has no symbol addInts_00000000 for export addInts listed in " & stale
    ) in c.messages, $c.json
    for e in o.json["exports"]:
      let expected = if e["name"].getStr == "addInts": "missing" else: "ok"
      doAssert e["status"].getStr == expected, $e

  block unreadable:
    let none = work / "None.json"
    let o = run(dll, "--manifest=" & none)
    o.expectError(2, none & ": cannot read the manifest")
    doAssert o.json["errors"][0]["file"].getStr == none
    let broken = work / "Broken.json"
    writeFile(
      broken,
      """{"host":"excel","exports": [{"name": "greet", "form": "function", """ &
        """"cell": true, "params": []}]}""",
    )
    run(dll, "--manifest", broken).expectError(
      2, broken & ": exports[0] (greet): field \"symbol\" is missing"
    )

  block usage:
    run().expectError(
      2, "no DLL given; usage: nimvbacheck", "UTF-8 locale", "DLL you trust"
    )
    run(dll, "--frobnicate").expectError(2, "unknown option --frobnicate")
    block emptyValue:
      # `$BAS` empty and a quoted "" are values, not omitted options.
      let module = work / "EmptyUsage.bas"
      writeFile(module, basText)
      proc refused(label: string, args: seq[string], need: string) =
        let o = run(args)
        doAssert o.code == 2, label & " exited " & $o.code & ", expected 2"
        doAssert need in o.messages, label & ": no \"" & need & "\" in the usage error"

      proc placed(words: seq[string], place: string, withCall: bool): seq[string] =
        let tail =
          if withCall and place != "afterCall":
            @["call", "touch"]
          else:
            @[]
        if place == "before":
          words & @[dll] & tail
        elif place == "after":
          @[dll] & words & tail
        else:
          @[dll, "call", "touch"] & words

      for option in ["--manifest", "--bas", "--usage", "--timeout"]:
        let need =
          if option == "--timeout":
            option & " needs a number of seconds"
          else:
            option & " needs a file name"
        let forms =
          @[("=", @[option & "="]), (":", @[option & ":"]), ("''", @[option, ""])]
        for item in forms:
          let form = item[0]
          let words = item[1]
          for withCall in [false, true]:
            let callNote = if withCall: " call" else: ""
            for place in ["before", "after"]:
              refused(
                option & form & " " & place & callNote,
                placed(words, place, withCall),
                need,
              )
            if withCall:
              refused(
                option & form & " afterCall call",
                placed(words, "afterCall", true),
                need,
              )
      let usageNeed = "--usage needs a file name"
      refused("--usage= beside bas", @[dll, "--bas", module, "--usage="], usageNeed)
      refused(
        "--usage '' beside bas", @[dll, "--bas", module, "--usage", ""], usageNeed
      )
      refused("--usage: beside bas", @[dll, "--bas", module, "--usage:"], usageNeed)
      refused(
        "--usage= beside bas before", @["--usage=", "--bas", module, dll], usageNeed
      )
      refused(
        "--usage '' beside bas before",
        @["--usage", "", "--bas", module, dll],
        usageNeed,
      )
      refused(
        "--usage= beside bas call",
        @[dll, "--bas", module, "--usage=", "call", "touch"],
        usageNeed,
      )

  proc call(name: string, args = ""): Outcome =
    if args.len == 0:
      run(dll, "call", name)
    else:
      run(dll, "call", name, args)

  proc expectResult(o: Outcome, expected: string) =
    doAssert o.code == 0, "exit " & $o.code & ": " & $o.json
    doAssert o.json["status"].getInt == 0, $o.json
    doAssert $o.json["result"] == expected,
      "result " & $o.json["result"] & ", expected " & expected

  proc expectStatus(o: Outcome, status: int, error: string) =
    doAssert o.code == 1, "exit " & $o.code & ": " & $o.json
    doAssert o.json["status"].getInt == status, $o.json
    doAssert o.json["error"].getStr == error, $o.json

  block callScalars:
    call("greet", """["Jörg"]""").expectResult("\"héllo, Jörg\"")
    let argFile = work / "greet-args.json"
    writeFile(argFile, """["Jörg"]""")
    call("greet", "@" & argFile).expectResult("\"héllo, Jörg\"")
    run(dll, "call", "greet", "@").expectError(2, "@ needs a file name")
    run(dll, "call", "greet", "@" & (work / "no-args.json")).expectError(
      2, "cannot read"
    )
    let badUtf = work / "bad-utf8.json"
    writeFile(badUtf, "[\"a\xffb\"]")
    run(dll, "call", "greet", "@" & badUtf).expectError(2, "valid UTF-8", "byte 3")
    # validateUtf8 accepts these; the strict walk refuses them before the call.
    let overlong = work / "overlong.json"
    writeFile(overlong, "[\"" & "\xE0\x81\x81" & "\"]")
    run(dll, "call", "greet", "@" & overlong).expectError(
      2, overlong & " is not valid UTF-8 at byte 2"
    )
    let surrogate = work / "surrogate.json"
    writeFile(surrogate, "[\"" & "\xED\xA0\x80" & "\"]")
    run(dll, "call", "echoCell", "@" & surrogate).expectError(
      2, surrogate & " is not valid UTF-8 at byte 2"
    )
    let past = work / "past.json"
    writeFile(past, "[\"" & "\xF4\x90\x80\x80" & "\"]")
    run(dll, "call", "echoCell", "@" & past).expectError(
      2, past & " is not valid UTF-8 at byte 2"
    )
    call("greet", """["Jörg 😀"]""").expectResult("\"héllo, Jörg 😀\"")
    call("addInts", "[2, 3]").expectResult("5")
    call("mix", "[-2, 200, 1.5, 9000000000, 0.25]").expectResult("9000000199.75")
    call("mix", "[1, 2, 0.5, 3]").expectResult("7.0") # e takes the literal 0.5
    call("isOn", "[true]").expectResult("true")
    call("isOn", "[false]").expectResult("false")
    call("touch").expectResult("null")
    call("touch", "[]").expectResult("null")

  block callResultKind:
    # The stub's result Variant against the manifest's `result`: addInts leaves a Long,
    # touch leaves Empty, isOn a Boolean.
    var m = parseJson(manifestText)
    m["exports"][1]["result"]["vba"] = %"Double"
    m["exports"][3]["result"] = newJNull()
    m["exports"][4]["result"] = %*{"nim": "int32", "vba": "Long"}
    let manifest = work / "Kinds.json"
    writeFile(manifest, $m)
    proc expectKind(o: Outcome, message: string) =
      doAssert o.code == 1 and o.json["status"].getInt == 0, $o.json
      doAssert message in o.messages, "no \"" & message & "\" in " & $o.json

    let o = run(dll, "--manifest", manifest, "call", "addInts", "[2, 3]")
    o.expectKind(
      "addInts returned status 0 with a result of Variant type 3; " &
        "expected Double (5) (per " & manifest & ")"
    )
    doAssert o.json["result"].getInt == 5, $o.json
    run(dll, "--manifest", manifest, "call", "isOn", "[true]").expectKind(
      "isOn returned status 0 with a result of Variant type 11; expected Empty (0), " &
        "as \"result\" is null"
    )
    run(dll, "--manifest", manifest, "call", "touch").expectKind(
      "touch returned status 0 with a result of Variant type 0; expected Long (3)"
    )

  block callStatus:
    call("greet", """[""]""").expectStatus(2, "greet: name is empty")
    call("greet", "[null]").expectStatus(2, "greet: name is empty") # vbNullString
    call("addInts", "[2147483647, 1]").expectStatus(3, "addInts: over- or underflow")

  block callVariants:
    call("echoCell", "[[[1, 2, 3], [4, 5, 6]]]").expectResult(
      "[[1.0,2.0,3.0],[4.0,5.0,6.0]]"
    )
    call("describe", "[[[1, 2, 3], [4, 5, 6]]]").expectResult(
      "\"2-D (1 to 2, 1 to 3): 1.0 2.0 3.0 4.0 5.0 6.0\""
    )
    call("echoCell", """[[1, "a", true, null, {"error": 2015}]]""").expectResult(
      """[1.0,"a",true,null,{"error":2015}]"""
    )
    call("describe", """[[1, "a", true, null, {"error": 2015}]]""").expectResult(
      "\"1-D (0 to 4): 1.0 a true Empty Error 2015\""
    )
    call("echoCell", """["Jörg 😀"]""").expectResult("\"Jörg 😀\"")
    call("echoCell", "[null]").expectResult("null")
    call("describe", "[null]").expectResult("\"Empty\"")
    call("echoCell", "[[]]").expectResult("[]")
    call("doubleTable").expectResult("[[11.0,12.0,13.0],[21.0,22.0,23.0]]")
    let o = call("negate", "[4.5]")
    o.expectResult("null")
    doAssert $o.json["writeBack"] == """{"values":-4.5}""", $o.json
    call("negate", "[true]").expectStatus(1, "negate: values is not a number")

  block callWorksheetErrors:
    var shortErrors = newJArray()
    var rawErrors = newJArray()
    for (short, raw) in [
      (2000, errNull),
      (2007, errDiv0),
      (2015, errValue),
      (2023, errRef),
      (2029, errName),
      (2036, errNum),
      (2042, errNA),
    ]:
      shortErrors.add %*{"error": short}
      rawErrors.add %*{"error": raw}
    for errors in [shortErrors, rawErrors]:
      call("echoCell", $(%*[errors])).expectResult($shortErrors)
    call("echoCell", """[{"error": 2041}]""").expectResult("""{"error":2041}""")
    call("echoCell", """[{"error": -7}]""").expectResult("""{"scode":-7}""")
    var rawError: VARIANT
    rawError.vt = VT_ERROR
    for (scode, json) in [
      (2042'i32, %*{"scode": 2042}), # errorCell(2042): no worksheet error, so raw
      (errNA, %*{"error": 2042}), # errorCell(errNA): #N/A
      (0x800A07FD'i32, %*{"error": 2045}), # #SPILL!: a newer error keeps its number
    ]:
      rawError.scode = scode
      let printed = toJson(addr rawError)
      doAssert printed == json, "scode " & $scode & " printed " & $printed

  block callRefused:
    call("addInts", "[1]").expectError(1, "addInts takes 2 arguments (a, b), got 1")
    call("addInts", "[1, 2, 3]").expectError(
      1, "addInts takes 2 arguments (a, b), got 3"
    )
    call("mix", "[1, 2]").expectError(
      1, "mix takes 4 to 5 arguments (a, b, c, d, e), got 2"
    )
    call("addInts", "[1.5, 2]").expectError(
      1,
      "addInts argument 1 (a): expected a whole " &
        "number from -2147483648 to 2147483647 (Long), got 1.5",
    )
    call("addInts", "[1, 3000000000]").expectError(
      1,
      "addInts argument 2 (b): expected a " &
        "whole number from -2147483648 to 2147483647 (Long), got 3000000000",
    )
    call("mix", "[1, 256, 0, 0]").expectError(
      1,
      "mix argument 2 (b): expected a whole " & "number from 0 to 255 (Byte), got 256",
    )
    call("mix", "[1, 2, 1e39, 0]").expectError(
      1, "mix argument 3 (c): expected a number " & "a Single holds"
    )
    call("greet", "[5]").expectError(
      1, "greet argument 1 (name): expected text (String) or " & "null, got 5"
    )
    call("isOn", "[1]").expectError(
      1, "isOn argument 1 (flag): expected true or false " & "(Boolean), got 1"
    )
    call("echoCell", "[[[1, 2], [3]]]").expectError(
      1, "echoCell argument 1 (value) row 2: " & "expected 2 values like row 1, got [3]"
    )
    call("echoCell", "[[[1, [2]]]]").expectError(
      1,
      "echoCell argument 1 (value) row 1 " &
        "column 2: expected one value (a table has two levels), got [2]",
    )
    call("echoCell", "[[1, [2]]]").expectError(
      1,
      "echoCell argument 1 (value) row 1: " &
        "expected an array like row 1 (a table), got 1",
    )
    call("echoCell", """[{"error": "x"}]""").expectError(
      1,
      "echoCell argument 1 (value): " & "expected {\"error\": <code>} for an error value",
    )
    # Text from the command line is UTF-16 made UTF-8; a manifest's bytes are not checked.
    let badDefault = work / "BadDefault.json"
    writeFile(
      badDefault,
      manifestText.replace(
        "\"vba\": \"String\", \"writeBack\": false, \"default\": \"\"",
        "\"vba\": \"String\", \"writeBack\": false, \"default\": \"\\\"a\xffb\\\"\"",
      ),
    )
    run(dll, "--manifest", badDefault, "call", "greet").expectError(
      1, "greet argument 1 " & "(name): expected valid UTF-8 text"
    )
    # "" is no default: refused before the DLL is loaded.
    run(
      work / "Missing.dll", "--manifest", dir / "CheckLib.json", "call", "greet", "[]"
    )
      .expectError(1, "greet takes 1 argument (name), got 0")
    let numbered = work / "NumberDefault.json"
    writeFile(
      numbered, manifestText.replace("\"default\": \"0.5\"", "\"default\": 0.5")
    )
    run(dll, "--manifest", numbered, "call", "mix", "[1, 2, 0, 0]").expectError(
      2, "field \"default\" is not the VBA literal text"
    )
    let flagOff = work / "FlagOff.json"
    writeFile(
      flagOff,
      manifestText.replace(
        "\"vba\": \"Boolean\", \"writeBack\": false, \"default\": \"\"",
        "\"vba\": \"Boolean\", \"writeBack\": false, \"default\": \"False\"",
      ),
    )
    let o = run(dll, "--manifest", flagOff, "call", "isOn", "[]")
    doAssert o.code == 0 and o.json["result"].getBool == false, $o.json
    let quoted = work / "Quoted.json"
    writeFile(
      quoted,
      manifestText.replace(
        "\"vba\": \"String\", \"writeBack\": false, \"default\": \"\"",
        "\"vba\": \"String\", \"writeBack\": false, \"default\": \"\\\"say \\\"\\\"hi\\\"\\\"\\\"\"",
      ),
    )
    run(dll, "--manifest", quoted, "call", "greet", "[]").expectResult(
      "\"héllo, say \\\"hi\\\"\""
    )
    # A quote inside the literal must be doubled; the closing quote is not half of a pair.
    for (literal, message) in [
      ("\"x\"\"\"", ""), ("\"a\"b\"", "is not doubled"), ("\"ab\"\"", "is not doubled")
    ]:
      let path = work / "Literal.json"
      var m = parseJson(manifestText)
      m["exports"][0]["params"][0]["default"] = %literal
      writeFile(path, $m)
      let o = run(dll, "--manifest", path, "call", "greet", "[]")
      if message.len == 0:
        o.expectResult("\"héllo, x\\\"\"")
      else:
        o.expectError(
          1,
          "greet argument 1 (name): default " & literal & " has a quote that " & message,
        )
    call("nope", "[]").expectError(1, "has no export nope")
    call("greet", "not json").expectError(2, "the arguments are not JSON")
    # std/json refuses a lone high surrogate; an escaped backslash before "ud800" is plain text.
    call("greet", """["\ud800"]""").expectError(2, "the arguments are not JSON")
    # std/json accepts a lone low surrogate; the strict UTF-8 walk refuses it as other invalid
    # text is refused (exit 1, "expected valid UTF-8 text").
    call("echoCell", """["\udc00"]""").expectError(1, "expected valid UTF-8 text")
    call("greet", """["\\ud800"]""").expectResult("\"héllo, \\\\ud800\"")
    call("greet", """{"name": 1}""").expectError(
      2, "the arguments are not a JSON array"
    )

  let bas = dir / "CheckLib.bas"
  writeFile(bas, basText)

  proc checkBas(text: string, name = "Planted.bas", manifest = ""): Outcome =
    let path = work / name
    writeFile(path, text)
    if manifest.len == 0:
      run(dll, "--bas", path)
    else:
      run(dll, "--manifest", manifest, "--bas", path)

  block basGood:
    let o = run(dll, "--bas", bas)
    doAssert o.code == 0 and o.json["ok"].getBool, $o.json
    doAssert o.json["bas"]["aliases"].getInt == 9, $o.json
    doAssert o.json["bas"]["module"].getStr == "CheckLib", $o.json

  block cellRequired:
    # Missing `cell` and a non-boolean are the same error and exit, on the report, `--bas`
    # and `call`. The fixture's functions are `"cell": true` and do not refuse a cell.
    const msg = "field \"cell\" is not true or false"
    proc stripped(name: string, drop: bool): string =
      var m = parseJson(manifestText)
      if drop:
        m["exports"][0].delete("cell")
      else:
        m["exports"][0]["cell"] = newJInt(0)
      result = work / name
      writeFile(result, $m)

    let none = stripped("NoCell.json", true)
    let notBool = stripped("NotBool.json", false)
    for path in [none, notBool]:
      run(dll, "--manifest", path).expectError(2, msg)
      run(dll, "--manifest", path, "--bas", bas).expectError(2, msg)
      run(dll, "--manifest", path, "call", "greet", "[]").expectError(2, msg)

  block basSupportSymbol:
    # An alias starting `nimvba_` is the library's own: it must be in the DLL, need not be
    # in the manifest, and its Declare's shape is not checked.
    let support = work / "Support.bas"
    writeFile(
      support,
      basText.replace(
        "Option Explicit\r\n",
        "Option Explicit\r\n" &
          "Private Declare PtrSafe Function nvs_about Lib \"CheckLib.dll\" Alias " &
          "\"nimvba_about\" (ByVal odd As Long) As Variant\r\n",
      ),
    )
    let o = run(dll, "--bas", support)
    doAssert o.code == 0 and o.json["ok"].getBool, $o.json
    doAssert o.json["bas"]["aliases"].getInt == 10, $o.json
    let gone = work / "SupportGone.bas"
    writeFile(gone, readFile(support).replace("\"nimvba_about\"", "\"nimvba_gone\""))
    let g = run(dll, "--bas", gone)
    g.expectError(
      1,
      gone & " line 4: Alias \"nimvba_gone\" is a support symbol of the " &
        "nimvba library and is not in CheckLib.dll",
    )
    doAssert g.json["errors"].len == 1, $g.json

  block basStaleAlias:
    let path = work / "Planted.bas"
    let o =
      checkBas(basText.replace("Alias \"greet_929d7ea8\"", "Alias \"greet_deadbeef\""))
    o.expectError(
      1,
      path & " line 8: Alias \"greet_deadbeef\" (export greet) is in " &
        "neither CheckLib.dll nor " & dir / "CheckLib.json" & "; it lists greet as " &
        "greet_929d7ea8: the module is stale, import the generated CheckLib.bas again",
      path & " declares no stub for export greet (greet_929d7ea8 in ",
    )
    doAssert o.json["errors"][0]["export"].getStr == "greet", $o.json
    doAssert o.json["errors"][0]["line"].getInt == 8, $o.json

  block basAliasNotInManifest:
    var m = parseJson(manifestText)
    m["exports"].elems.delete(4) # touch
    let manifest = work / "NoTouch.json"
    writeFile(manifest, $m)
    let path = work / "Planted.bas"
    checkBas(basText, manifest = manifest).expectError(
      1,
      path & " line 17: Alias " &
        "\"touch_0fc85ad9\" (export touch) is in CheckLib.dll but not in " & manifest,
    )

  block basMissingDeclare:
    let path = work / "Planted.bas"
    let declare =
      "Private Declare PtrSafe Function nv_touch Lib \"CheckLib.dll\" Alias " &
      "\"touch_0fc85ad9\" ( _\r\n    ByRef result As Variant) As Long\r\n"
    doAssert declare in basText
    checkBas(basText.replace(declare, "")).expectError(
      1, path & " declares no stub for " & "export touch (touch_0fc85ad9 in "
    )

  block basFewArgs:
    # One argument of addInts is missing; the trailing result slot is still there.
    let text = basText.replace(
      "ByVal a As Long, ByVal b As Long, ByRef result As Variant",
      "ByVal a As Long, ByRef result As Variant",
    )
    checkBas(text, "CheckLib_few.bas").expectError(
      1, "export addInts", "parameter b", "expected ByVal b As Long"
    )

  block basByValVariant:
    # echoCell's Variant is ByRef in the manifest; the planted Declare passes it ByVal.
    let decl =
      "Alias \"echoCell\" ( _\r\n    ByRef value As Variant, ByRef result As Variant)"
    doAssert decl in basText
    let text = basText.replace(
      decl,
      "Alias \"echoCell\" ( _\r\n    ByVal value As Variant, ByRef result As Variant)",
    )
    checkBas(text, "CheckLib_byval.bas").expectError(
      1, "export echoCell", "parameter value", "expected ByRef value As Variant"
    )

  block basDeclareShape:
    let longPtr = basText.replace(
      "ByVal name As LongPtr, ByRef result As Variant",
      "ByVal name As String, ByRef result As Variant",
    )
    checkBas(longPtr, "CheckLib_text.bas").expectError(
      1, "export greet", "parameter name", "expected ByVal name As LongPtr"
    )
    let flag = basText.replace(
      "ByVal flag As Long, ByRef result As Variant",
      "ByVal flag As Boolean, ByRef result As Variant",
    )
    checkBas(flag, "CheckLib_bool.bas").expectError(
      1, "export isOn", "parameter flag", "expected ByVal flag As Long"
    )
    let ret = basText.replace(
      "Alias \"touch_0fc85ad9\" ( _\r\n    ByRef result As Variant) As Long",
      "Alias \"touch_0fc85ad9\" ( _\r\n    ByRef result As Variant) As Integer",
    )
    doAssert "As Integer" in ret
    checkBas(ret, "CheckLib_ret.bas").expectError(
      1, "export touch", "expected As Long", "got As Integer"
    )

  block basWriteBack:
    var m = parseJson(manifestText)
    for e in m["exports"].elems:
      if e["name"].getStr == "addInts":
        e["params"][0]["writeBack"] = %true
    let manifest = work / "WriteBack.json"
    writeFile(manifest, $m)
    # Write-back is a Variant only: on a Long the manifest is refused for every command.
    checkBas(basText, manifest = manifest).expectError(
      2, "exports[1] (addInts) parameter a",
      "\"writeBack\" is true but VBA type \"Long\" is not Variant",
    )
    run(dll, "--manifest", manifest, "call", "addInts", "[1, 2]").expectError(
      2, "\"writeBack\" is true but VBA type \"Long\" is not Variant"
    )

  block basResultSlot:
    # The trailing parameter of a stub is `ByRef ... As Variant` under any name.
    let last = "Alias \"touch_0fc85ad9\" ( _\r\n    ByRef result As Variant)"
    doAssert last in basText
    proc touch(decl: string): string =
      basText.replace(last, "Alias \"touch_0fc85ad9\" ( _\r\n    " & decl & ")")

    checkBas(touch("ByRef nvl_result As Variant"), "CheckLib_slot.bas").expectResultOk()
    let line =
      work / "CheckLib_slot.bas line 17: Declare for export touch parameter result: " &
      "expected ByRef result As Variant, got "
    for decl in ["ByVal x As Variant", "ByRef x As Long"]:
      checkBas(touch(decl), "CheckLib_slot.bas").expectError(1, line & decl)

  block basParameterName:
    # Every parameter before the trailing one keeps its name.
    var m = parseJson(manifestText)
    for e in m["exports"].elems:
      if e["name"].getStr == "addInts":
        e["params"][0]["name"] = %"other"
    let manifest = work / "Renamed.json"
    writeFile(manifest, $m)
    checkBas(basText, manifest = manifest).expectError(
      1, "export addInts",
      "parameter other: expected ByVal other As Long, got ByVal a As Long",
    )

  block basSignature:
    let text = basText.replace(
      "Public Function addInts(ByVal a As Long, ByVal b As Long) As Long",
      "Public Function addInts(ByVal a As Integer, ByVal b As Long) As Long",
    )
    checkBas(text, "CheckLib_sig.bas").expectError(
      1, "export addInts", "vbaSignature",
      "Public Function addInts(ByVal a As Long, ByVal b As Long) As Long",
    )
    let continued = basText.replace(
      "Public Function addInts(ByVal a As Long, ByVal b As Long) As Long",
      "Public Function addInts(ByVal a As Long, _\r\n        ByVal b As Long) As Long",
    )
    checkBas(continued, "CheckLib_cont.bas").expectResultOk()

  block basResultType:
    var m = parseJson(manifestText)
    for e in m["exports"].elems:
      if e["name"].getStr == "greet":
        e["result"]["vba"] = %"Long"
    let manifest = work / "GreetLong.json"
    writeFile(manifest, $m)
    checkBas(basText, manifest = manifest).expectError(
      1, "export greet", "result type", "is String", "expected Long"
    )

  block basFileRules:
    let path = work / "Planted.bas"
    checkBas(basText.replace("\r\n", "\n")).expectError(
      1,
      path & ": 150 line(s) end with " & "LF only, the first is line 1; expected CRLF",
    )
    checkBas(basText.replace("Option Explicit\r\n", "Option Explicit\r")).expectError(
      1, path & ": 1 CR(s) without LF, the first on line 3; expected CRLF"
    )
    checkBas(basText.replace("Option Explicit", "Option Explicit ' Jörg")).expectError(
      1, path & " line 3 column 20: byte 0xC3 is not ASCII"
    )
    checkBas(
      basText.replace("Option Explicit", "Option Explicit '" & repeat("x", 1010))
    )
      .expectError(
        1, path & " line 3 has 1027 characters; VBA imports lines of at most 1023"
      )
    checkBas(
      basText.replace("Option Explicit", "Option Explicit '" & repeat("x", 1006))
    )
      .expectResultOk()

  block basModuleName:
    let path = work / "Planted.bas"
    checkBas(basText.replace("VB_Name = \"CheckLib\"", "VB_Name = \"Other\""))
      .expectError(
        1,
        path &
          " is module \"Other\" (Attribute VB_Name, line 1); expected \"CheckLib\", " &
          "the DLL's base name",
      )
    checkBas(basText.replace("Attribute VB_Name = \"CheckLib\"\r\n", "")).expectError(
      1,
      path & " has no Attribute VB_Name line; expected Attribute VB_Name = \"CheckLib\"",
    )

  block basUsage:
    run(dll, "--bas", work / "None.bas").expectError(
      2, work / "None.bas" & ": cannot read the VBA module"
    )
    run(dll, "--bas", bas, "call", "touch").expectError(2, "call takes no --bas")

  let usage = dir / "CheckLib_Usage.bas"
  writeFile(usage, usageText)
  let broken = dir / "CheckLib_Broken.bas"
  writeFile(broken, brokenText)

  block usageGood:
    let o = run(dll, "--bas", bas, "--usage", usage)
    o.expectResultOk()
    doAssert o.json["usage"]["calls"].getInt == 18, $o.json
      # not p.touch, o.greet, .Run, Show's greet

  block usageBroken:
    let o = run(dll, "--bas", bas, "--usage", broken)
    o.expectError(
      1,
      broken & " line 6: addInts is called with 3 arguments; " & bas &
        " line 36 declares " &
        "it with 2: Public Function addInts(ByVal a As Long, ByVal b As Long) As Long",
      broken & " line 8: CheckLib.nope is not declared in " & bas,
      broken & " line 9: CheckLib_Reset is not declared in " & bas,
      broken & " line 11: mix is called with 3 arguments; " & bas & " line 43 declares " &
        "it with 4 to 5: Public Function mix(",
      broken & " line 12: negate is called with 2 arguments; " & bas &
        " line 89 declares " & "it with 1: Public Sub negate(ByRef values As Variant)",
      broken & " line 12: negate is called with 3 arguments",
    )
    doAssert "twice" notin o.messages, "twice is no export of CheckLib.json"
    var lines: seq[int]
    for e in o.json["errors"]:
      doAssert e["file"].getStr == broken, $e
      lines.add e["line"].getInt
    doAssert lines == @[6, 8, 9, 11, 12, 12], $lines

  block usageNamed:
    let calls = work / "Named.bas"
    writeFile(
      calls,
      "Sub N()\r\n    mix b:=1, c:=2, d:=3, e:=4\r\n" &
        "    mix z:=1, a:=1, b:=2, c:=3, d:=4\r\n    mix a:=1, a:=2, b:=2, c:=3, d:=4\r\n" &
        "    mix a:=1, 2, 3, 4\r\n    Dim x(addInts(1))\r\n    ReDim y(addInts(1, 2))\r\nEnd Sub\r\n",
    )
    let o = run(dll, "--bas", bas, "--usage", calls)
    o.expectError(
      1,
      calls & " line 2: mix leaves out parameter a",
      calls & " line 3: mix has no parameter z",
      calls & " line 4: mix gives parameter a twice",
      calls & " line 5: mix passes a positional argument after a named one",
      calls & " line 6: addInts is called with 1 argument",
    )
    doAssert "line 7:" notin o.messages,
      "ReDim bound with the right count:\n" & o.messages

  block usageParamArray:
    let more = work / "More.bas"
    writeFile(
      more,
      basText & "Public Sub CheckLib_Log(ByVal level As Long, ParamArray " &
        "parts() As Variant)\r\nEnd Sub\r\n",
    )
    let calls = work / "Calls.bas"
    writeFile(
      calls,
      "Sub Logs()\r\n    CheckLib_Log 1, \"a\", \"b\", \"c\"\r\n" &
        "    CheckLib_Log 1\r\n    CheckLib_Log\r\nEnd Sub\r\n",
    )
    let o = run(dll, "--bas", more, "--usage", calls)
    o.expectError(
      1,
      calls & " line 4: CheckLib_Log is called with 0 arguments; " & more &
        " line 151 declares it with at least 1",
    )
    doAssert o.json["errors"].len == 1, $o.json

  block usageWin64:
    # The stubs under `#Else` repeat each public name. Saw fail first: with the last
    # declaration taken, the message quoted line 155 and `ByRef text As Variant`.
    let more = work / "Bitness.bas"
    writeFile(
      more,
      basText & "#If Win64 Then\r\n" &
        "Public Sub CheckLib_Say(ByVal text As String)\r\nEnd Sub\r\n#Else\r\n" &
        "Public Sub CheckLib_Say(ByRef text As Variant)\r\nEnd Sub\r\n#End If\r\n",
    )
    let calls = work / "Says.bas"
    writeFile(calls, "Sub S()\r\n    CheckLib_Say \"a\", \"b\"\r\nEnd Sub\r\n")
    let o = run(dll, "--bas", more, "--usage", calls)
    o.expectError(
      1,
      calls & " line 2: CheckLib_Say is called with 2 arguments; " & more &
        " line 152 declares it with 1: Public Sub CheckLib_Say(ByVal text As String)",
    )
    doAssert o.json["errors"].len == 1, $o.json

  block usageSyntaxWords:
    # Exports named like words of VBA's syntax. Saw fail first: `On Error` and `Step 2`
    # were reported as calls with 0 arguments.
    let more = work / "Words.bas"
    var procs = ""
    for name in ["alias", "error", "lib", "ptrsafe", "step"]:
      procs.add "Public Sub " & name &
        "(ByVal a As Long, ByVal b As Long)\r\nEnd Sub\r\n"
    writeFile(more, basText & procs)
    let calls = work / "Syntax.bas"
    writeFile(
      calls,
      "Private Declare PtrSafe Sub S Lib \"k\" Alias \"T\" ()\r\n" &
        "Sub W()\r\n    On Error GoTo x\r\n    On Error Resume Next\r\n" &
        "    For i = 1 To 9 Step 2\r\n    Next i\r\n    Error 5\r\nx:\r\nEnd Sub\r\n",
    )
    let o = run(dll, "--bas", more, "--usage", calls)
    o.expectResultOk()
    doAssert o.json["usage"]["calls"].getInt == 0, $o.json

  block usageUndeclaredExport:
    # The manifest lists `twice`, the module does not declare it: a stale module.
    var m = parseJson(manifestText)
    var twice = m["exports"][1].copy
    twice["name"] = %"twice"
    twice["symbol"] = %"twice_558ab51c"
    m["exports"].add twice
    let manifest = work / "Twice.json"
    writeFile(manifest, $m)
    run(dll, "--manifest", manifest, "--bas", bas, "--usage", broken).expectError(
      1,
      broken & " line 10: twice is not declared in " & bas & "; " & manifest &
        " lists export twice: import the generated CheckLib.bas again",
    )

  block usageNeedsBas:
    run(dll, "--usage", usage).expectError(2, "--usage needs --bas")

  block callCrash:
    # Each way a stub can end the process, one that prints and one that never returns: one
    # JSON object each, and afterwards no process of the tool and no temporary file.
    let temp = work / "temp"
    createDir(temp)
    let oldTemp = (getEnv("TMP"), getEnv("TEMP"))
    putEnv("TMP", temp)
    putEnv("TEMP", temp)
    proc stub(name: string, options: varargs[string]): Outcome =
      let manifest = work / name & ".json"
      writeFile(
        manifest,
        """{"host":"excel","exports":[{"name":"""" & name & """","symbol":"""" & name &
          """","form":"sub","cell":false,"params":[]}]}""",
      )
      run(@[dll, "--manifest", manifest] & @options & @["call", name])

    proc crashed(o: Outcome, error: string, output = "") =
      doAssert o.code == 1 and o.json["status"].getStr == "crash", $o.json
      doAssert error in o.json["error"].getStr, $o.json
      doAssert output in o.json{"output"}.getStr, $o.json

    stub("boom").crashed(
      "the DLL ended the process before a result: exit code 1", "SIGSEGV"
    )
    stub("raised").crashed(
      "the DLL ended the process before a result: exit code 0xE06D7363"
    )
    stub("oleCrash").crashed("the DLL ended the process before a result: exit code")
    stub("quitPrinting").crashed(
      "the DLL ended the process before a result: exit code 4", "exit proc ran"
    )
    let p = stub("prints")
    doAssert p.code == 0 and p.json["status"].getInt == 0 and
      p.json["result"].getInt == 42, $p.json
    doAssert p.json["output"].getStr.strip == "noise from stub", $p.json
    let bad = stub("badUtf8")
    doAssert bad.code == 0 and bad.json["status"].getInt == 0 and
      bad.json["result"].getInt == 2, $bad.json
    doAssert bad.json["output"].getStr == "ok??? mid??? end", $bad.json
    doAssert bad.text.isUtf8, "the output is not UTF-8: " & bad.text.escape
    stub("hang", "--timeout", "3").crashed(
      "no result within 3 s: the command was stopped"
    )
    # A process the DLL leaves running (Wine starts its debugger so after a crash) ends
    # with the tool, so it keeps neither the temporary files nor the tool's output open.
    let spawned = stub("spawns")
    doAssert spawned.code == 0 and spawned.json["status"].getInt == 0, $spawned.json
    let h = OpenProcess(SYNCHRONIZE, FALSE, DWORD(spawned.json["result"].getInt))
    if h != 0:
      let ended = WaitForSingleObject(h, 5000) == WAIT_OBJECT_0
      discard CloseHandle(h)
      doAssert ended, "the process the DLL started outlived the tool"
    putEnv("TMP", oldTemp[0])
    putEnv("TEMP", oldTemp[1])
    var left: seq[string]
    for kind, path in walkDir(temp):
      left.add path
    doAssert left.len == 0, $left
    let leftTools = toolChildren(GetCurrentProcessId())
    doAssert leftTools == 0,
      "a checker this test started, or its child, is still running: " & $leftTools

  block childOption:
    # `--child` is the tool's own spelling for its child: typed by hand it needs a handle the
    # parent made, so a number that is no such file is refused.
    for args in [@["--child"], @["--child", "5", dll], @["--child", "x", dll]]:
      run(args).expectError(2, "--child is the tool's own option for its child process")

  block timeoutOption:
    run(dll, "--timeout", "0").expectError(
      2, "--timeout takes a whole number of seconds"
    )
    run(dll, "--timeout", "1000001").expectError(2, "from 1 to 1000000, not 1000001")
    run(dll, "--timeout").expectError(2, "--timeout needs a number of seconds")
    let o = run(dll, "--timeout=5", "call", "addInts", "[2, 3]")
    doAssert o.code == 0 and o.json["result"].getInt == 5, $o.json

  block parentKilled:
    # Kill one checker after its child has entered the stub. Its job must remove the child
    # and nvc* files while another checker is still waiting to print its result.
    let manifest = work / "hang-parent.json"
    writeFile(
      manifest,
      """{"host":"excel","exports":[{"name":"waitForRelease","symbol":"waitForRelease",""" &
        """"form":"sub","cell":false,"params":[]}]}""",
    )

    proc startChecker(temp: string): Process =
      let oldTemp = (getEnv("TMP"), getEnv("TEMP"))
      putEnv("TMP", temp)
      putEnv("TEMP", temp)
      defer:
        putEnv("TMP", oldTemp[0])
        putEnv("TEMP", oldTemp[1])
      startTool(
        [dll, "call", "waitForRelease", "--timeout", "40", "--manifest", manifest]
      )

    proc waitForStub(temp: string) =
      let ready = temp / "ready"
      for i in 1 .. 100:
        if fileExists(ready):
          break
        sleep(100)
      doAssert fileExists(ready), "the checker did not reach waitForRelease in " & temp

    proc tempFiles(temp: string): seq[string] =
      for _, path in walkDir(temp):
        if path.extractFilename.toLowerAscii.startsWith("nvc"):
          result.add path

    proc stopChecker(p: Process, temp: string) =
      defer:
        terminate(p)
        close(p)
      # Release a child even if the job failed to kill it.
      writeFile(temp / "release", "")

    block outlivedChild:
      let temp = createTempDir("outlived-", "", work)
      let parent = startChecker(temp)
      defer:
        stopChecker(parent, temp)
      waitForStub(temp)
      countOutlivedChild(parent, temp)

    let peerTemp = createTempDir("peertemp-", "", work)
    let peer = startChecker(peerTemp)
    defer:
      stopChecker(peer, peerTemp)
    waitForStub(peerTemp)
    block:
      let temp = createTempDir("jobtemp-", "", work)
      let parent = startChecker(temp)
      defer:
        stopChecker(parent, temp)
      waitForStub(temp)
      doAssert tempFiles(temp).len > 0, "the child left no nvc* file in " & temp
      let parentId = DWORD(parent.processID)
      let h = OpenProcess(PROCESS_TERMINATE, FALSE, parentId)
      doAssert h != 0, "could not open the parent to kill it"
      discard TerminateProcess(h, 1)
      discard CloseHandle(h)
      var leftProcs = 0
      var leftFiles: seq[string] = @[]
      var gone = false
      for i in 1 .. 50:
        leftProcs = toolChildren(parentId)
        leftFiles = tempFiles(temp)
        if leftProcs == 0 and leftFiles.len == 0:
          gone = true
          break
        sleep(100)
      doAssert gone,
        "after the parent was killed: " & $leftProcs & " tool processes, nvc files " &
          $leftFiles
    writeFile(peerTemp / "release", "")
    let code = waitForExit(peer, 5000)
    let output = peer.outputStream.readAll()
    doAssert output.len > 0, "not one JSON object from the concurrent checker"
    doAssert code == 0 and parseJson(output)["status"].getInt == 0, output

main()
