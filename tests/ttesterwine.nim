## Fixture tests for `## Under Wine` in tests/tester.nim, run on a copy beside throwaway
## marked files in `tests/windows/`: one that prints and exits 0 passes as a Windows program
## without DISPLAY, one that exits 3 fails with its output shown, and one that loops is
## killed at the timeout with no process left of those seen in the run's Wine prefix, which
## has exactly one wineserver even when that server starts late. Without zig, wine or
## wineserver on PATH a marked file is SKIPPED with the missing tools named and the exit
## status stays 0; `--compile-only` needs only zig. Required flags (`nim asan`) skip it, a
## `wine` that fails or hangs creating the prefix fails the test with the reason, a helper
## without the `t` prefix is not discovered, and two tests of one name are refused.
## Each of these breaks a probe: not reading the mark, not discovering `tests/windows/`,
## dropping the duplicate check, a skip or its `--compile-only` exception, compiling marked
## files natively or running them without Wine, passing DISPLAY, a TMPDIR per Wine process,
## a pipe instead of `--exec-direct`, not waiting for the server to listen, ignoring the
## prefix's exit status or timeout, or stopping the server without `wineserver -k`.
## The Wine environment holds `winedbg.exe=d` in WINEDLLOVERRIDES, alone and after a value
## already set; replacing it with another override fails the `debuggerOff` block.
## SIGTERM to the runner PID once a Wine test prints from its loop must stop that prefix's
## server and remove the prefix (exit 143); SIGINT and SIGHUP share its handler. Dropping
## the stop handler leaves the wineserver and the prefix after SIGTERM; replacing the run
## loop's stop check with `discard` keeps the runner until the test's timeout.
## Without the outer Nim watch, ending only Nim leaves the looping Wine test, server,
## prefix and private build and temporary directories behind. Ending only Nim must
## also remove the private runner directory: omitting the shell's removal of that
## directory leaves `nimvba-tester-*` under TMPDIR. Skipping the watch in
## the wineboot wait leaves the runner alive during a stalled prefix setup.
## Skipping the Wine cleanup helper leaves live processes and private directories after
## SIGKILL to just the runner, both during Wine setup and after the Wine loop starts.
## Keeping that helper blocked on its pipe (it never leaves the readiness read) leaves a
## `--wine-cleanup` process after a normal end and after SIGTERM, SIGHUP and the outer Nim
## gone. Those checks match its command line and the run's paths: it has no WINEPREFIX.
## A helper that never becomes ready (`-d:testerCleanupHold` sleeps before the ready byte)
## must fail only the Wine tests, once, as a wineserver setup failure does. Letting that
## IOError escape ends the runner with a traceback and no FAIL line.
## Opening `winecleanup.log` outside the helper's try, or reporting that failure as a
## missing log, leaves the early exit unreported. A log that cannot be opened must fail
## the Wine test with the helper's message from the readiness pipe.
## A cleanup failure after the release (`-d:testerCleanupFail` raises in the helper) must
## reach `winecleanup.log`; closing that log before the handler writes the cause loses it
## and leaves "Bad file descriptor". Making the helper's pipes fail with EMFILE
## (`-d:testerCleanupNoPipes`) must fail only the Wine test; dropping OSError from the
## start's handler ends the runner with a traceback.
## A second looping run and its server must survive the first run's cleanup.
## Disarming at receipt of the release byte leaks Wine if the runner dies in teardown.
## During Wine setup a stalled `wineserver -k` must be ended and the remaining processes
## swept. Skipping the command, its deadline or the sweep breaks that case.
## The nested runners reuse the caller's Zig global cache. A nested runner's
## `ZIG_GLOBAL_CACHE_DIR` equals the caller's, so reverting to a fixture-local Zig cache
## fails the cache selection probe. Dropping `ZIG_GLOBAL_CACHE_DIR` from a nested
## runner's environment leaves a `zig` directory in its private cache.
## Expired waits report their limit and output tail. A missed start also reports the startup
## stage and its log tail.
## With a fixed shared limit, `--timeout:60` let the outer runner kill this file first.
## A hang planted in the stand-in Windows compiler must report the shared deadline and
## the Windows runner stage before the outer limit.
## A pipe and `readLines` for child output hangs the file until the outer limit.
## The runner built for Windows and run by Wine (a stand-in compiler copies prebuilt programs)
## stops a test that loops past its limit and ends with it reported, prints the limit line and,
## with GITHUB_ACTIONS set, a line per step, keeps taskkill's output out of its own, passes a
## test whose child outlives it holding its output, and ends cleanly although that child keeps
## its file in the build directory. Each breaks a probe: an unbounded wait after the kill
## (`taskkill ... >NUL 2>&1` through execCmd hangs it), a blocking read of the output in
## `--exec` mode, and removing the run's directories without catching the failure.
## Runs alone: the looping fixture must outlast the timeout while the others finish within it.
## Not on Windows: Wine runs Windows programs on other hosts only.

import
  std/[
    assertions, monotimes, os, osproc, posix, sequtils, strtabs, strutils, tempfiles,
    times,
  ]
import runnerenv

proc wineProcesses(
    prefix: string, descendants = false, includeHelpers = false
): seq[(int, string)] =
  ## PID and command line for each process with this prefix, or one under it.
  let marker = "\0WINEPREFIX=" & prefix & (if descendants: $DirSep else: "\0")
  let helper = "\0--wine-cleanup\0" & prefix & DirSep
  for kind, path in walkDir("/proc"):
    let name = path.extractFilename
    if kind == pcDir and name.len > 0 and name.allCharsInSet(Digits):
      try:
        let matchesPrefix = marker in "\0" & readFile(path / "environ") & "\0"
        if matchesPrefix or includeHelpers:
          let cmd = readFile(path / "cmdline")
          if matchesPrefix or helper in cmd:
            result.add (parseInt(name), cmd.replace('\0', ' '))
      except IOError, OSError:
        discard

proc alive(pid: int): bool =
  ## A zombie has ended; it only waits for its parent.
  try:
    result = readFile("/proc/" & $pid & "/stat").rsplit(')', 1)[1].strip[0] != 'Z'
  except IOError, OSError:
    result = false

proc cleanupLeft(root: string): seq[(int, string)] =
  ## Alive processes of this run, including a `--wine-cleanup` helper. The helper has no
  ## WINEPREFIX, so it matches only by command line and a path under root.
  for p in wineProcesses(root, descendants = true, includeHelpers = true):
    if alive(p[0]):
      result.add p

proc prefixesNamed(root: string): seq[string] =
  ## `wineprefix` directories under root. Symlinks are not followed.
  if not dirExists(root):
    return
  for kind, path in walkDir(root):
    if kind == pcDir:
      if path.extractFilename == "wineprefix":
        result.add path
      else:
        result.add prefixesNamed(path)

proc logTail(path, output: string): string =
  let lines = output.strip.splitLines
  "\n" & path.extractFilename & ":\n" & lines[max(0, lines.len - 7) .. ^1].join("\n")

proc logTail(path: string): string =
  try:
    result = logTail(path, readFile(path))
  except IOError:
    result = ""

proc startupDetails(root, outputFile: string): string =
  let output =
    if fileExists(outputFile):
      readFile(outputFile)
    else:
      ""
  var stage = "compiling"
  var details = ""
  for run in walkDirs(root / "run-*"):
    let prefixLog = run / "wineprefix.log"
    if "START  run twloop" in output:
      stage = "running"
      details = logTail(run / "twloop.log")
    elif fileExists(prefixLog) or dirExists(run / "tmp" / "wineprefix") or
        "wineserver did not start" in output:
      stage = "creating the prefix"
      details = logTail(prefixLog)
    else:
      details = logTail(run / "twloop.compile.log")
  result = "\nWine startup stage: " & stage & logTail(outputFile) & details

proc main() =
  let started = getMonoTime()
  let timeout = parseInt(getEnv("NIM_TEST_TIMEOUT", "900"))
  # Leave up to 30 s of the outer runner's limit for cleanup.
  let sharedLimit = max(timeout, 30) - 30
  let unlimited = initDuration(seconds = high(int64))
  let budget =
    if timeout == 0:
      unlimited
    else:
      initDuration(seconds = sharedLimit)

  let fx = createTempDir("nimvba-ttesterwine-", "")
  defer:
    # A failed assertion can leave a helper blocked on a Wine process or already removing
    # the prefix. End fixture processes before removing the same directories here.
    for _ in 1 .. 100:
      let left = wineProcesses(fx, descendants = true, includeHelpers = true)
      if left.len == 0:
        break
      for (pid, _) in left:
        discard posix.kill(pid.Pid, SIGKILL)
      sleep(50)
    removeDir(fx)

  # Resolve relative paths before launching children in the fixture's working directory.
  let xdgCache = getEnv("XDG_CACHE_HOME")
  let zigDefault = (if xdgCache.len > 0: xdgCache
  else: getHomeDir() / ".cache") / "zig"
  let zigCache = absolutePath(getEnv("ZIG_GLOBAL_CACHE_DIR", zigDefault))

  template poll(
      pending: untyped, limit: int, step, diagnostics: string, observe: untyped
  ) =
    let began = getMonoTime()
    let remaining = budget - (began - started)
    let own =
      if limit == 0:
        unlimited
      else:
        initDuration(seconds = limit)
    let until = min(remaining, own)
    while pending:
      doAssert getMonoTime() - began < until,
        "timed out waiting for " & step & ": " & (
          if own <= remaining: "its own limit of " & $limit & " s ran out"
          else: "the shared deadline of " & $sharedLimit & " s ran out"
        ) & diagnostics
      observe
      sleep(50)

  proc finish(child: Process) =
    if child.running:
      discard posix.kill(child.processID.Pid, SIGKILL)
      for p in wineProcesses(fx, descendants = true):
        discard posix.kill(p[0].Pid, SIGKILL)
      for _ in 1 .. 40:
        if not child.running:
          break
        sleep(50)
    child.close()

  let testDir = currentSourcePath().parentDir
  let tests = fx / "tests"
  let windows = tests / "windows"
  for d in [windows, fx / "tools", fx / "nowhere", fx / "zigonly", fx / "zigbash"]:
    createDir(d)
  copyFile(testDir / "tester.nim", tests / "tester.nim")
  # The runner reads the cross flags from config.nims (`nim winFlags`), which names tools/zigcc.
  copyFile(testDir.parentDir / "config.nims", fx / "config.nims")
  copyFile(
    testDir.parentDir / "tools" / "zigcommand.nim", fx / "tools" / "zigcommand.nim"
  )
  copyFileWithPermissions(testDir.parentDir / "tools" / "zigcc", fx / "tools" / "zigcc")
  writeFile(
    windows / "twpass.nim",
    """
## Under Wine: fixture
import std/[os, strutils]
static:
  let compileTmp = getEnv("TMPDIR")
  doAssert compileTmp.len > 0 and getTempDir().startsWith(compileTmp),
    "the cross-compile has no private TMPDIR: " & getTempDir()
echo "WINE-PASS ", hostOS, " ", getEnv("WINEPREFIX").len > 0, " display=", getEnv("DISPLAY"),
  " overrides=", getEnv("WINEDLLOVERRIDES"), "|"
""",
  )
  writeFile(
    windows / "twfail.nim",
    "## Under Wine: fixture\necho \"WINE-FAIL-OUTPUT\"\nquit 3\n",
  )
  writeFile(
    windows / "twloop.nim",
    """
## Under Wine: fixture
import std/os
echo "WINE-LOOP-STARTED"
while true: sleep 100
""",
  )
  writeFile(windows / "helper.nim", "## Under Wine: not a test\nquit 1\n")

  # A descendant can hold a pipe open after its parent exits. Read a file instead.
  # exec keeps the PID we monitor and signal.
  proc launch(
      exe: string, args: seq[string], env: StringTableRef, output: string, dir = fx
  ): Process =
    let childEnv =
      if env == nil:
        plainEnv()
      else:
        env
    childEnv["ZIG_GLOBAL_CACHE_DIR"] = zigCache
    startProcess(
      "/bin/sh",
      workingDir = dir,
      env = childEnv,
      options = {poParentStreams},
      args =
        @["-c", "out=$1; shift; exec \"$@\" > \"$out\" 2>&1", "sh", output, exe] & args,
    )

  proc capture(
      exe: string, args: seq[string], env: StringTableRef = nil
  ): (string, int) =
    let output = fx / "command.out"
    let child = launch(exe, args, env, output)
    defer:
      finish(child)
    poll(child.running, 0, exe & " " & args.join(" "), logTail(output)):
      discard
    var text = readFile(output)
    text.stripLineEnd()
    result = (text, child.peekExitCode())

  proc buildRunner(name: string, flags: seq[string] = @[]): string =
    result = fx / name.addFileExt(ExeExt)
    let (output, code) = capture(
      getCurrentCompilerExe(),
      @[
        "c",
        "--skipParentCfg:on",
        "--skipUserCfg:on",
        "--hints:off",
        "--warnings:off",
        "--nimcache:" & fx / "runner-cache" / name,
        "-o:" & result,
      ] & flags & @[tests / "tester.nim"],
    )
    doAssert code == 0, output

  proc invoke(
      exe: string,
      args: seq[string],
      path = getEnv("PATH"),
      hang = "",
      cacheHome = "",
      overrides = "",
  ): (string, int) =
    let env = plainEnv()
    env["PATH"] = path
    env["FAKE_WINE_HANG"] = hang
    if overrides.len > 0:
      env["WINEDLLOVERRIDES"] = overrides
    else:
      env.del("WINEDLLOVERRIDES")
    env["XDG_CACHE_HOME"] =
      if cacheHome.len > 0:
        cacheHome
      else:
        fx / "cache"
    result = capture(exe, args, env)

  let runner = buildRunner("tester")
  let zig = findExe("zig")
  let haveWine =
    zig.len > 0 and findExe("wine").len > 0 and findExe("wineserver").len > 0

  block discovery:
    let (output, code) = invoke(runner, @["helper"])
    doAssert code == 2 and "no test named helper" in output, output
    writeFile(tests / "twpass.nim", "discard\n")
    defer:
      removeFile(tests / "twpass.nim")
    let (dup, dupCode) = invoke(runner, @["twpass"])
    doAssert dupCode == 2 and "two tests named twpass" in dup, dup

  block missingTools:
    let (output, code) = invoke(runner, @["twpass"], path = fx / "nowhere")
    doAssert code == 0, output
    doAssert "SKIP   twpass (zig, wine, wineserver not found on PATH)" in output, output
    doAssert "0 of 0 passed, 0 FAILED, 0 flaky, 1 skipped" in output, output
    let (built, builtCode) =
      invoke(runner, @["twpass", "--compile-only"], path = fx / "nowhere")
    doAssert builtCode == 0 and "SKIP   twpass (zig not found on PATH)" in built, built
    if zig.len > 0:
      createSymlink(zig, fx / "zigonly" / "zig")
      let (noWine, noWineCode) = invoke(runner, @["twpass"], path = fx / "zigonly")
      doAssert noWineCode == 0, noWine
      doAssert "SKIP   twpass (wine, wineserver not found on PATH)" in noWine, noWine
      # tools/zigcc starts with `#!/usr/bin/env bash`.
      createSymlink(zig, fx / "zigbash" / "zig")
      createSymlink(findExe("bash"), fx / "zigbash" / "bash")
      let (compiled, compiledCode) =
        invoke(runner, @["twpass", "--compile-only"], path = fx / "zigbash")
      doAssert compiledCode == 0 and "BUILT  twpass" in compiled and
        "1 of 1 compiled, 0 FAILED" in compiled, compiled

  block requiredFlags:
    let required = buildRunner("required", @["-d:testerRequiredFlags=-d:required"])
    let (output, code) = invoke(required, @["twpass"])
    doAssert code == 0 and "SKIP   twpass (the required flags" in output, output

  block cacheSelection:
    let callerCache = absolutePath(getEnv("ZIG_GLOBAL_CACHE_DIR", zigDefault))
    let (got, code) = capture(findExe("printenv"), @["ZIG_GLOBAL_CACHE_DIR"])
    doAssert code == 0 and got == callerCache,
      "nested ZIG_GLOBAL_CACHE_DIR is not the caller's " & callerCache & " but " & got

  if not haveWine:
    echo "ttesterwine: zig, wine or wineserver is missing; the Wine runs were not checked"
    return

  block failedPrefix:
    # A `wine` that fails or hangs creating the prefix fails every Wine test with the reason.
    let bin = fx / "badwine"
    createDir(bin)
    for tool in ["zig", "bash", "wineserver"]:
      createSymlink(findExe(tool), bin / tool)
    writeFile(
      bin / "wine",
      "#!/bin/sh\necho BAD-WINE \"$@\"\n" & "if [ -n \"$FAKE_WINE_HANG\" ]; then exec " &
        findExe("sleep") & " 60; fi\nexit 7\n",
    )
    setFilePermissions(bin / "wine", {fpUserRead, fpUserWrite, fpUserExec})
    let (output, code) = invoke(runner, @["twpass", "--once"], path = bin)
    doAssert code == 1 and "FAIL   twpass (exit 1," in output, output
    doAssert "creating the Wine prefix failed with exit 7" in output and
      "BAD-WINE wineboot --init" in output, output
    let (hung, hungCode) =
      invoke(runner, @["twpass", "--once", "--timeout:2"], path = bin, hang = "1")
    doAssert hungCode == 1 and "creating the Wine prefix timed out after 2s" in hung,
      hung

  block helperNotReady:
    # The hold build sleeps before the ready byte. One attempt must fail only the Wine
    # tests; a second Wine test must not start another helper.
    let hold = buildRunner("hold", @["-d:testerCleanupHold"])
    writeFile(tests / "tnative.nim", "echo \"NATIVE-OK\"\n")
    defer:
      removeFile(tests / "tnative.nim")
    let cacheHome = fx / "cache-hold"
    let (output, code) =
      invoke(hold, @["tnative", "twpass", "twfail", "--once"], cacheHome = cacheHome)
    doAssert "unhandled exception" notin output, output
    doAssert code == 1, output
    doAssert "PASS   tnative" in output, output
    doAssert "FAIL   twpass (exit 1," in output, output
    doAssert "FAIL   twfail (exit 1," in output, output
    doAssert "Wine cleanup helper did not become ready" in output, output
    doAssert "1 of 3 passed, 2 FAILED, 0 flaky" in output, output
    var holds = 0
    for run in walkDirs(cacheHome / "nim" / "nimvba-tests" / "run-*"):
      let log = run / "winecleanup.log"
      if fileExists(log):
        holds += count(readFile(log), "not signalling ready")
    doAssert holds == 1, "helper readiness was attempted " & $holds & " times"

  block helperLogUnopenable:
    # The log path is a directory, so open fails. The helper must say so on the
    # readiness pipe, and the runner must report that early exit, not a missing log.
    let cacheHome = fx / "cache-nolog"
    createDir(cacheHome)
    let env = plainEnv()
    env["XDG_CACHE_HOME"] = cacheHome
    let outFile = fx / "nolog.out"
    let child = launch(runner, @["twpass", "--once"], env, outFile)
    defer:
      finish(child)
    var planted = false
    let runs = cacheHome / "nim" / "nimvba-tests"
    poll(child.running, 0, "a helper that cannot open its log", logTail(outFile)):
      if not planted and dirExists(runs):
        for run in walkDirs(runs / "run-*"):
          let log = run / "winecleanup.log"
          if not fileExists(log) and not dirExists(log):
            createDir(log)
            planted = true
    let code = child.peekExitCode()
    let output = readFile(outFile)
    doAssert planted, "the run directory never appeared" & logTail(outFile)
    doAssert "unhandled exception" notin output, output
    doAssert "exited early" in output, output
    doAssert "Wine cleanup failed for" in output, output
    doAssert "did not become ready" notin output, output
    doAssert code == 1 and "FAIL   twpass (exit 1," in output, output
    doAssert "0 of 1 passed, 1 FAILED, 0 flaky" in output, output

  block helperFailsAfterRelease:
    # The cleanup build fails the helper after its release. The cause must reach
    # winecleanup.log: closing the log before the handler writes to it loses the cause
    # and leaves a write to a closed file instead.
    let failing = buildRunner("failing", @["-d:testerCleanupFail=true"])
    let cacheHome = fx / "cache-failing"
    let (output, _) = invoke(failing, @["twpass", "--once"], cacheHome = cacheHome)
    doAssert "unhandled exception" notin output, output
    var logs = 0
    for run in walkDirs(cacheHome / "nim" / "nimvba-tests" / "run-*"):
      let log = run / "winecleanup.log"
      if fileExists(log):
        logs += 1
        let text = readFile(log)
        doAssert "Wine cleanup failed for" in text and
          "cleanup failure injected by the test build" in text,
          "the helper's cause is not in its log: " & text
        doAssert "Bad file descriptor" notin text, text
    doAssert logs == 1, "the helper's log was found " & $logs & " times"

  block helperPipesFail:
    # The cleanup build fails making the helper's pipes with an out-of-descriptors error.
    # That fails the Wine test with the reason; the native test still runs.
    let pipes = buildRunner("pipes", @["-d:testerCleanupNoPipes=true"])
    writeFile(tests / "tnative.nim", "echo \"NATIVE-OK\"\n")
    defer:
      removeFile(tests / "tnative.nim")
    let (output, code) =
      invoke(pipes, @["tnative", "twpass", "--once"], cacheHome = fx / "cache-pipes")
    doAssert "unhandled exception" notin output, output
    doAssert code == 1, output
    doAssert "PASS   tnative" in output, output
    doAssert "FAIL   twpass (exit 1," in output, output
    doAssert "Too many open files" in output, output
    doAssert "1 of 2 passed, 1 FAILED, 0 flaky" in output, output

  block runUnderWine:
    # A wineserver that starts late: the runner must wait until it listens, or the first
    # Wine client starts a second, detached server.
    let slow = fx / "slowserver"
    createDir(slow)
    writeFile(
      slow / "wineserver",
      "#!/bin/sh\n" & findExe("sleep") & " 1\nexec " & quoteShell(findExe("wineserver")) &
        " \"$@\"\n",
    )
    setFilePermissions(slow / "wineserver", {fpUserRead, fpUserWrite, fpUserExec})
    let env = plainEnv()
    env["XDG_CACHE_HOME"] = fx / "cache"
    env["PATH"] = slow & PathSep & getEnv("PATH")
    env["DISPLAY"] = ":4242" # must not reach Wine
    # Output into a file: a leftover process holding a pipe would hang this test.
    let outFile = fx / "wine-run.out"
    let child = launch(
      runner,
      @["twpass", "twfail", "twloop", "--jobs:3", "--once", "--timeout:15"],
      env,
      outFile,
    )
    defer:
      finish(child)
    # Every process seen in the run's prefix while it runs; none may outlive the runner.
    var seen: seq[(int, string)]
    poll(child.running, 0, "the three Wine tests", logTail(outFile)):
      for p in wineProcesses(fx, descendants = true):
        if p notin seen:
          seen.add p
    let code = child.peekExitCode()
    var left: seq[(int, string)]
    var helpers: seq[(int, string)] = @[]
    for _ in 1 .. 100:
      left.setLen(0)
      for p in seen:
        if alive(p[0]):
          left.add p
      helpers = cleanupLeft(fx / "cache")
      if left.len == 0 and helpers.len == 0:
        break
      sleep(100)
    for p in left:
      discard posix.kill(p[0].Pid, SIGKILL)
    for p in helpers:
      discard posix.kill(p[0].Pid, SIGKILL)
    doAssert left.len == 0, "Wine processes left after the runner ended: " & $left
    doAssert helpers.len == 0,
      "Wine cleanup helper left after the runner ended: " & $helpers
    let output = readFile(outFile)
    doAssert code == 1 and "1 of 3 passed, 2 FAILED, 0 flaky" in output, output
    doAssert "PASS   twpass" in output, output
    doAssert "FAIL   twfail (exit 3," in output and "WINE-FAIL-OUTPUT" in output, output
    doAssert "FAIL   twloop (timed out after 15s," in output and
      "WINE-LOOP-STARTED" in output, output
    var loopSeen = false
    var servers: seq[int]
    for (pid, cmd) in seen:
      if "twloop.exe" in cmd:
        loopSeen = true
      # `wineserver -k` at the end is a client asking the server to stop.
      if "wineserver" in cmd and "-k" notin cmd.splitWhitespace and pid notin servers:
        servers.add pid
    doAssert loopSeen, "the looping Wine test was not observed: " & $seen
    doAssert servers.len == 1, "not one wineserver for the run: " & $seen

  block debuggerOff:
    # The crash debugger is off with no value set and after one that is already set.
    for (given, expected) in [
      ("", "winedbg.exe=d"), ("mscoree=d;mshtml=d", "mscoree=d;mshtml=d;winedbg.exe=d")
    ]:
      let (output, code) = invoke(runner, @["twpass", "--once"], overrides = given)
      doAssert code == 0 and "PASS   twpass" in output, output
      let helpers = cleanupLeft(fx / "cache")
      doAssert helpers.len == 0,
        "Wine cleanup helper left after a normal end: " & $helpers
      var logText = ""
      for run in walkDirs(fx / "cache" / "nim" / "nimvba-tests" / "run-*"):
        if fileExists(run / "twpass.log") and
            "overrides=" & expected & "|" in readFile(run / "twpass.log"):
          logText = readFile(run / "twpass.log")
      doAssert logText.len > 0, "no run with WINEDLLOVERRIDES=" & expected

  block passOutput:
    let logs = fx / "cache" / "nim" / "nimvba-tests"
    var found = false
    for run in walkDirs(logs / "run-*"):
      if fileExists(run / "twloop.log"): # the run of runUnderWine
        doAssert "WINE-PASS windows true display= overrides=winedbg.exe=d|" in
          readFile(run / "twpass.log"), readFile(run / "twpass.log")
        found = true
    doAssert found, "no log of the passing Wine run"

  block stoppedRunner:
    # Signal just one PID, either the runner or the outer Nim. The server shares
    # their group, so a group signal would also reach it.
    proc stopSleepingWine(sig: cint, viaNim = false, boot = false, teardown = false) =
      let suffix =
        if boot:
          "-boot"
        elif teardown:
          "-teardown"
        else:
          ""
      let cacheHome = fx / ("cache-sig" & $sig.int & suffix)
      let args = @["twloop", "--once", "--timeout:180"]
      createDir(cacheHome)
      let env = plainEnv()
      env["XDG_CACHE_HOME"] = cacheHome
      let stopMarker = cacheHome / "wineserver-k"
      if boot:
        env["PATH"] = fx / "badwine" & PathSep & getEnv("PATH")
        env["FAKE_WINE_HANG"] = "1"
      if teardown or (boot and sig == SIGKILL):
        let bin = cacheHome / "stallserver"
        createDir(bin)
        writeFile(
          bin / "wineserver",
          """
#!/bin/sh
if [ "$1" = -k ] && [ ! -e "$STOP_MARKER" ]; then
  printf '%s\n' "$WINEPREFIX" "$TMPDIR" > "$STOP_MARKER"
  exec sleep 60
fi
exec """ &
            " " & quoteShell(findExe("wineserver")) & " \"$@\"\n",
        )
        setFilePermissions(bin / "wineserver", {fpUserRead, fpUserWrite, fpUserExec})
        env["PATH"] = bin & PathSep & env["PATH"]
        env["STOP_MARKER"] = stopMarker
      env["TMPDIR"] = cacheHome
      env["GITHUB_ACTIONS"] = "true"
        # START lines distinguish running from setup failures.
      let root = cacheHome / "nim" / "nimvba-tests"
      let outFile = fx / "stop.out"
      let child =
        if viaNim:
          launch(
            getCurrentCompilerExe(),
            @["--skipParentCfg:on", "test"] & args,
            env,
            outFile,
          )
        else:
          launch(runner, args, env, outFile)
      var prefix = ""
      var runnerPid = 0
      defer:
        if runnerPid > 0 and alive(runnerPid):
          discard posix.kill(runnerPid.Pid, SIGTERM)
          for _ in 1 .. 100:
            if not alive(runnerPid):
              break
            sleep(50)
        finish(child)
        for pdir in prefixesNamed(root):
          for p in wineProcesses(pdir):
            discard posix.kill(p[0].Pid, SIGKILL)
      let log = if boot: "wineprefix.log" else: "twloop.log"
      let marker = if boot: "BAD-WINE wineboot --init" else: "WINE-LOOP-STARTED"
      var ready = false
      poll(
        child.running,
        0,
        marker & " before signal " & $sig.int,
        startupDetails(root, outFile),
      ):
        let found = prefixesNamed(root)
        if found.len > 0:
          prefix = found[0]
        for run in walkDirs(root / "run-*"):
          try:
            if marker in readFile(run / log):
              ready = true
          except IOError:
            discard
        if ready and prefix.len > 0:
          break
      doAssert ready and prefix.len > 0 and child.running,
        marker & " missing before signal " & $sig.int & startupDetails(root, outFile)
      # The foreground wineserver is a direct child of the runner.
      for (pid, cmd) in wineProcesses(prefix):
        if "wineserver" in cmd and "-f" in cmd.splitWhitespace():
          let stat = readFile("/proc/" & $pid & "/stat")
          runnerPid = parseInt(stat.rsplit(')', 1)[1].splitWhitespace()[1])
      doAssert runnerPid > 0 and alive(runnerPid), "no runner for " & prefix
      let wineTemp = prefix.parentDir / "wine"
      doAssert dirExists(wineTemp), "no private Wine TMPDIR for " & prefix
      let controlHome = fx / "cache-control"
      let controlRoot = controlHome / "nim" / "nimvba-tests"
      var control: Process = nil
      var controlPrefix = ""
      var controlPids: seq[int]
      defer:
        if control != nil:
          if control.running:
            discard posix.kill(control.processID.Pid, SIGTERM)
          for _ in 1 .. 100:
            if not control.running:
              break
            sleep(50)
          finish(control)
          for pdir in prefixesNamed(controlRoot):
            for p in wineProcesses(pdir):
              discard posix.kill(p[0].Pid, SIGKILL)
      if sig == SIGKILL and not (boot or teardown):
        let controlOut = fx / "control.out"
        env["XDG_CACHE_HOME"] = controlHome
        control = launch(runner, args, env, controlOut)
        poll(
          control.running,
          0,
          "the control Wine loop",
          startupDetails(controlRoot, controlOut),
        ):
          for pdir in prefixesNamed(controlRoot):
            if marker in logTail(pdir.parentDir.parentDir / log):
              controlPrefix = pdir
          if controlPrefix.len > 0:
            break
        doAssert controlPrefix.len > 0 and control.running,
          "the control Wine loop did not start" & startupDetails(
            controlRoot, controlOut
          )
        for (pid, cmd) in wineProcesses(controlPrefix):
          if ("wineserver" in cmd and "-f" in cmd.splitWhitespace) or
              cmd.strip.endsWith("twloop.exe"):
            controlPids.add pid
        doAssert controlPids.len >= 2,
          "missing control Wine processes: " & $wineProcesses(controlPrefix)
      if teardown:
        doAssert posix.kill(child.processID.Pid, SIGTERM) == 0
        poll(child.running, 8, "the stalled wineserver -k", logTail(outFile)):
          if fileExists(stopMarker):
            break
        doAssert child.running and fileExists(stopMarker), "Wine teardown did not start"
      doAssert posix.kill(child.processID.Pid, sig) == 0
      poll(child.running, 30, "exit after signal " & $sig.int, logTail(outFile)):
        discard
      let code = child.peekExitCode()
      doAssert code == 128 + sig.int, "signal " & $sig.int & " exited " & $code
      var left: seq[(int, string)]
      var helpers: seq[(int, string)] = @[]
      let run = prefix.parentDir.parentDir
      poll(
        true,
        30,
        "Wine cleanup after signal " & $sig.int,
        logTail(outFile) & "\nWine prefix: " & prefix & "\nWine TMPDIR: " & wineTemp &
          "\nWine processes: " & $left & "\nCleanup helpers: " & $helpers,
      ):
        left.setLen(0)
        for p in wineProcesses(prefix):
          if alive(p[0]):
            left.add p
        if sig != SIGKILL:
          helpers = cleanupLeft(cacheHome)
        let runnersGone =
          not viaNim or toSeq(walkDirs(cacheHome / "nimvba-tester-*")).len == 0
        let helpersGone = sig == SIGKILL or helpers.len == 0
        if left.len == 0 and helpersGone and not alive(runnerPid) and runnersGone and
            not dirExists(prefix) and not dirExists(wineTemp):
          break
      if sig == SIGKILL:
        doAssert marker in logTail(run / log), "Wine log removed during crash cleanup"
        if boot:
          doAssert fileExists(stopMarker) and
            readFile(stopMarker).splitLines() == @[prefix, wineTemp, ""],
            "wineserver -k missed the run's Wine environment"
          doAssert "wineserver -k timed out" in logTail(run / "winecleanup.log"),
            "the stalled wineserver -k was not reported"
      else:
        doAssert not dirExists(run / "tmp") and not dirExists(run / "build"), run
      if control != nil:
        doAssert control.running and dirExists(controlPrefix) and
          dirExists(controlPrefix.parentDir / "wine") and controlPids.allIt(alive(it)),
          "crash cleanup disturbed the control Wine run"
      if viaNim:
        let runners = toSeq(walkDirs(cacheHome / "nimvba-tester-*"))
        doAssert runners.len == 0, "nimvba-tester directory left " & $runners

    stopSleepingWine(SIGKILL)
    stopSleepingWine(SIGKILL, boot = true)
    stopSleepingWine(SIGKILL, teardown = true)
    stopSleepingWine(SIGTERM)
    stopSleepingWine(SIGHUP, viaNim = true)
    stopSleepingWine(SIGTERM, viaNim = true, boot = true)

  block windowsRunner:
    # The runner built for Windows, run by Wine with a stand-in compiler: fakenim.exe copies
    # tests/<name>.exe to the output path. tloop never ends; tgrand starts a process that
    # inherits its output and sleeps, then ends with 0.
    let win = fx / "win"
    let winTests = win / "tests"
    createDir(winTests)
    copyFile(testDir / "tester.nim", winTests / "tester.nim")
    writeFile(
      win / "fixture.nim",
      """
import std/[os, osproc, strutils]
let me = getAppFilename().extractFilename.toLowerAscii
if me == "fakenim.exe":
  var output, source = ""
  for i in 1 .. paramCount():
    let a = paramStr(i)
    if a.startsWith("-o:"): output = a[3 .. ^1]
    elif a.endsWith(".nim"): source = a
  createDir(output.parentDir)
  copyFile(source.changeFileExt("exe"), output)
elif me == "tgrand.exe":
  if paramCount() > 0:
    sleep 60_000
  else:
    discard startProcess(getAppFilename(), args = ["child"], options = {poParentStreams})
    echo "GRAND-PARENT-DONE"
else:
  echo "LOOP-STARTED"
  while true: sleep 100
""",
    )
    let (flagLines, flagsCode) =
      invoke(getCurrentCompilerExe(), @["--hints:off", "winFlags"])
    doAssert flagsCode == 0, flagLines
    proc cross(source, exe: string, flags: seq[string] = @[]) =
      let (output, code) = capture(
        getCurrentCompilerExe(),
        @[
          "c",
          "--skipParentCfg:on",
          "--skipUserCfg:on",
          "--hints:off",
          "--warnings:off",
          "--nimcache:" & win / "cache" / exe.extractFilename,
          "-o:" & exe,
        ] & flagLines.splitLines & flags & @[source],
      )
      doAssert code == 0, output

    let fakeNim = win / "fakenim.exe"
    cross(win / "fixture.nim", fakeNim)
    for n in ["tloop", "tgrand"]:
      copyFile(fakeNim, winTests / n & ".exe")
      writeFile(winTests / n & ".nim", "discard\n")
    let runnerExe = win / "runner.exe"
    cross(winTests / "tester.nim", runnerExe, @["-d:testerNim=" & fakeNim])

    let env = newStringTable(modeCaseSensitive)
    for k, v in envPairs():
      if k notin ["CI", "DISPLAY", "WAYLAND_DISPLAY", "WINEDLLOVERRIDES"]:
        env[k] = v
    env["GITHUB_ACTIONS"] = "true"
    env["WINEPREFIX"] = win / "prefix"
    env["WINEDEBUG"] = "-all"
    env["XDG_CACHE_HOME"] = win / "xdg"
    # Into a file, not a pipe: processes left in the prefix would hold a pipe open.
    let outFile = win / "runner.out"
    let child = launch(
      findExe("wine"),
      @[runnerExe, "tloop", "tgrand", "--once", "--timeout:4"],
      env,
      outFile,
      win,
    )
    defer:
      finish(child)
    poll(child.running, 0, "the Windows runner after a timeout", logTail(outFile)):
      discard
    let code = child.peekExitCode()
    # tloop (Wine's taskkill has no /T before Wine 9) and tgrand's child are still up.
    let stop = startProcess(
      findExe("wineserver"), args = ["-k"], env = env, options = {poParentStreams}
    )
    defer:
      finish(stop)
    poll(stop.running, 10, "wineserver -k", ""):
      discard
    let output = readFile(outFile)
    doAssert code == 1 and "1 of 2 passed, 1 FAILED, 0 flaky" in output, output
    doAssert "START  compile tloop" in output and "START  run tloop" in output,
      "no step lines with GITHUB_ACTIONS set:\n" & output
    doAssert "LIMIT  run tloop passed its limit of 4s; stopping it" in output and
      "FAIL   tloop (timed out after 4s, log" in output, output
    doAssert "PASS   tgrand" in output,
      "the --exec wrapper waited for a process holding the test's output:\n" & output
    doAssert "taskkill" notin output and "unhandled exception" notin output, output
    var killLogs = 0
    for run in walkDirs(win / "xdg" / "nim" / "nimvba-tests" / "run-*"):
      for f in walkFiles(run / "kill-*.log"):
        inc killLogs
    doAssert killLogs == 1, "taskkill's output was not kept in the run's directory"

  # Zig puts its global cache under XDG_CACHE_HOME unless ZIG_GLOBAL_CACHE_DIR names one, so a
  # nested runner that did not get the shared folder leaves a `zig` folder in its own cache.
  for home in [fx / "cache", fx / "cache-sig" & $SIGTERM.int]:
    doAssert not dirExists(home / "zig"),
      "a nested runner built its own Zig cache: " & home

main()
