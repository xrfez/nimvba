## Test runner: compiles and runs every `tests/t*.nim` and `tests/windows/t*.nim` in its
## own process, several at a time, so a crash or leftover state in one file cannot reach
## another and a failure names its file. Works the same on Linux and Windows (no shell
## tools). Test names are file names without `.nim` and must be unique across both folders.
##
##   nim test [names] [options]
##   nim test -- [options]    # use -- when an option immediately follows test
##   nim c -r tests/tester.nim [names] [options]
##
## Options:
##   --jobs:N          parallel files (default: half the cores)
##   --timeout:S       seconds before a file counts as hung (default 300)
##   --flags:'...'     extra compiler flags for every file
##                     --flags:'--path:"dir with space"' keeps the path in one argument
##   --no-display      leave out files marked `## Needs display` (CI on Windows, servers)
##   --no-timing       leave out files marked `## Runs alone` (timing-sensitive)
##   --only-timing     run only those
##   --once            no second try for a failing file
##   --compile-only    compile the selected files without running them
##                     omit names to compile all files eligible under the filters
##
## A file's first comment lines can say:
##   ## Needs display: <why>     a window or GL context; under Xvfb when it exists
##   ## Runs alone: <why>        measures time: run after the others, one at a time
##   ## Not on Windows: <why>    POSIX-only (sockets, signals, modes): skipped on Windows
##   ## Under Wine: <why>        Windows-only: on other hosts it is cross-compiled as an x64
##                               Windows program and run with Wine; on Windows the mark is
##                               ignored and the file is compiled and run natively
## An `## Under Wine` file is cross-compiled with the flags `nim winFlags` prints (the ones
## `nim winRelease` uses: Zig as the C compiler, x64 Windows target), before the runner's
## build mode and before `--flags`. It needs `zig` on PATH, and `wine` and `wineserver` to run;
## without them it is reported as SKIP with the missing tool, counted as skipped in the
## summary, and does not change the exit status (`--compile-only` needs only `zig`). It is
## skipped under `nim asan`, whose sanitizer flags do not apply to a Windows cross-build.
## All Wine runs of one invocation share a private prefix (WINEPREFIX) named
## `wineprefix-<pid>` (this process's id) under its temporary directory, one TMPDIR (Wine
## finds the prefix's server through it) and a wineserver the runner starts for it, with
## WINEDEBUG=-all and no DISPLAY: Wine needs no display. The timeout kills the test's
## process group. At the end, on SIGTERM, SIGINT or SIGHUP, and when the runner dies from
## an unhandled exception, it stops that server with `wineserver -k` for this prefix, then
## by PID or process group for what remains (never by name), and removes the prefix. The
## handler only stores the signal number; cleanup runs from the main loop, then the runner
## exits with status 128 + the signal. A prefix left by SIGKILL stays until the next start,
## which removes any `wineprefix-<pid>` under the cache whose pid is no longer alive. A
## symlink of that name is unlinked, not followed.
## A failing file is retried once unless `--once` is set. The first failure is saved
## as `<name>.fail.log`, and the retry writes `<name>.log`. A successful retry is
## reported as FLAKY. The runner prints "N of M passed, K FAILED, F flaky" (with
## ", S skipped" when files were skipped) and exits with status 1 for failures and flaky
## tests, or 2 for invalid or empty selections.
## Each invocation gets its own build and log directories. Every compile and run
## gets a fresh temporary directory through TMPDIR, TMP, and TEMP (Wine runs share
## one TMPDIR, see below). The runner removes those directories at the end, and on the
## stop signals and unhandled exceptions above. Test
## builds inherit the runner's build mode and C compiler (Zig for `## Under Wine`)
## before applying `--flags`. The `nim asan` task supplies required sanitizer flags
## that are applied after `--flags`.
## A process stopped by the runner's deadline is reported as timed out. A test
## that returns status 124 is reported as "exit 124".

import std/[algorithm, os, osproc, parseopt, strtabs, strutils, tempfiles, times]
when defined(windows):
  import std/streams
else:
  import std/posix

when not defined(windows):
  # One store, read by the main loop. Cleanup is not async-signal-safe, so it does not
  # run here. Waits already return from sleep within 50 ms, so a self-pipe is not needed
  # to wake the loop; a volatile sig_atomic_t store is visible on the next poll.
  var stopSig {.volatile.}: Sig_atomic = 0

  # No frame, check, or allocation: this runs on the signal stack.
  proc onStop(sig: cint) {.noconv, gcsafe, raises: [], stackTrace: off.} =
    if stopSig == 0:
      stopSig = sig

  # quit saturates above 127, so a signal status (128 + n) cannot go through it.
  proc exitNow(code: int) {.noreturn.} =
    proc cExit(status: cint) {.importc: "exit", header: "<stdlib.h>", noreturn.}
    cExit(cint(code))

  proc installStopHandlers() =
    var action: Sigaction
    action.sa_handler = onStop
    action.sa_flags = 0 # no SA_RESTART: sleep returns and the loop sees stopSig
    discard sigemptyset(action.sa_mask)
    for sig in [SIGTERM, SIGINT, SIGHUP]:
      if sigaction(sig, action) != 0:
        quit "tester: could not install a stop handler for signal " & $sig, 1

  proc prefixPid(name: string): int =
    const mark = "wineprefix-"
    if name.startsWith(mark):
      let rest = name[mark.len .. ^1]
      if rest.len > 0 and rest.len <= 10 and rest.allCharsInSet(Digits):
        try:
          result = parseInt(rest)
        except ValueError:
          result = 0

  proc ownerAlive(pid: int): bool =
    ## True while a process with this pid exists. The stale-prefix sweep's guard.
    if pid <= 0:
      return true
    errno = 0
    result = posix.kill(pid.Pid, cint(0)) == 0 or errno != ESRCH

  proc removeStalePrefix(path: string; kind: PathComponent) =
    if kind == pcDir and not symlinkExists(path):
      removeDir(path)
    else:
      removeFile(path)

  proc sweepStalePrefixes(root: string) =
    if not dirExists(root): return
    var stack = @[root]
    while stack.len > 0:
      let dir = stack.pop()
      for kind, path in walkDir(dir):
        let owner = prefixPid(path.extractFilename)
        if owner != 0:
          if not ownerAlive(owner):
            removeStalePrefix(path, kind)
        elif kind == pcDir:
          stack.add path

  proc killRemainder(prefix: string) =
    ## Stop whatever of this prefix is still up, by PID and by process group when that
    ## pid leads one. Never by process name, and never another prefix.
    when defined(linux):
      let selfPid = getCurrentProcessId()
      let marker = "\0WINEPREFIX=" & prefix & "\0"
      for kind, path in walkDir("/proc"):
        let name = path.extractFilename
        if kind == pcDir and name.len > 0 and name.allCharsInSet(Digits):
          let pid = parseInt(name)
          if pid > 0 and pid != selfPid:
            var matched = false
            try:
              matched = marker in "\0" & readFile(path / "environ") & "\0"
            except IOError, OSError:
              matched = false
            if matched:
              discard posix.kill(-pid.Pid, SIGKILL)
              discard posix.kill(pid.Pid, SIGKILL)

template stopped(): bool =
  when defined(windows): false
  else: stopSig != 0

template signalStatus(): int =
  when defined(windows): 0
  else: 128 + int(stopSig)

type
  Test = object
    name, file, log: string
    skip: string ## why the file is neither compiled nor run; empty when it is
    display, alone, notWindows: bool
    wine: bool   ## marked `## Under Wine` on a host other than Windows
  Running = object
    idx: int
    p: Process
    started: float
  Outcome = object
    code: int
    timedOut: bool

const cCompiler =
  when defined(clang): "clang"
  elif defined(vcc): "vcc"
  elif defined(clang_cl): "clang_cl"
  elif defined(switch_gcc): "switch_gcc"
  elif defined(llvm_gcc): "llvm_gcc"
  elif defined(bcc): "bcc"
  elif defined(tcc): "tcc"
  elif defined(env): "env"
  elif defined(icl): "icl"
  elif defined(icc): "icc"
  elif defined(hipcc): "hipcc"
  elif defined(nvcc): "nvcc"
  else: "gcc"

const testerRequiredFlags {.strdefine.} = ""

proc header(f: string): tuple[display, alone, notWindows, underWine: bool] =
  for line in lines(f):
    if not line.startsWith("##"):
      break
    let l = line.toLowerAscii
    if l.startsWith("## needs display"): result.display = true
    if l.startsWith("## runs alone"): result.alone = true
    if l.startsWith("## not on windows"): result.notWindows = true
    if l.startsWith("## under wine"): result.underWine = true

proc splitFlags(s: string): seq[string] =
  # Quotes may start anywhere in a word. Keep backslashes as written for Windows paths.
  var word = ""
  var inWord = false
  var quote = '\0'
  for ch in s:
    if quote != '\0':
      if ch == quote: quote = '\0' else: word.add ch
    elif ch in {'\'', '"'}:
      quote = ch
      inWord = true
    elif ch in Whitespace:
      if inWord: result.add word
      word = ""
      inWord = false
    else:
      word.add ch
      inWord = true
  if inWord: result.add word

proc execMode() =
  ## tester --exec <log> <exe> [args]: run exe, save stdout and stderr to log, and exit
  ## with its exit code. On POSIX it first leads a new process group, so a timeout can kill
  ## the whole tree (xvfb-run, Xvfb, the test).
  ## tester --exec-direct ... (POSIX): the same, but exe writes straight into log and the
  ## run ends when exe exits. Wine leaves background processes (services.exe, explorer.exe)
  ## that inherit its output; through a pipe they would hold the run open until they end.
  when not defined(windows):
    discard setsid()
  let log = paramStr(2)
  var args: seq[string]
  for i in 4 .. paramCount(): args.add paramStr(i)
  let f = open(log, fmWrite)
  when not defined(windows):
    if paramStr(1) == "--exec-direct":
      discard dup2(f.getFileHandle, STDOUT_FILENO)
      discard dup2(f.getFileHandle, STDERR_FILENO)
      quit startProcess(paramStr(3), args = args, options = {poParentStreams}).waitForExit
  let p = startProcess(paramStr(3), args = args, options = {poStdErrToStdOut})
  # Written as it arrives (read() returns what is there), so a test killed for hanging still
  # leaves what it printed before it hung.
  var buf = newString(4096)
  while true:
    let n = when defined(windows): p.outputStream.readData(buf[0].addr, buf.len)
            else: posix.read(p.outputHandle.cint, buf[0].addr, buf.len)
    if n <= 0: break
    f.write buf[0 ..< n]
    f.flushFile
  let code = p.waitForExit
  p.close
  f.close
  quit code

proc main() =
  if paramCount() >= 3 and paramStr(1) in ["--exec", "--exec-direct"]:
    execMode()
  when not defined(windows):
    installStopHandlers()
  var
    jobs = max(1, countProcessors() div 2)
    flags = ""
    timeout = 300
    noDisplay, noTiming, onlyTiming, once, compileOnly = false
    names: seq[string]
  for kind, key, val in getopt():
    case kind
    of cmdLongOption, cmdShortOption:
      case key
      of "jobs", "j": jobs = max(1, parseInt(val))
      of "flags": flags = val
      of "timeout": timeout = parseInt(val)
      of "no-display": noDisplay = true
      of "no-timing": noTiming = true
      of "only-timing": onlyTiming = true
      of "once": once = true
      of "compile-only": compileOnly = true
      else: quit "tester: unknown option --" & key, 2
    of cmdArgument:
      names.add key.extractFilename.changeFileExt("")
    of cmdEnd:
      discard

  let
    dir = currentSourcePath().parentDir
    cacheRoot = absolutePath(getEnv("XDG_CACHE_HOME", getTempDir())) / "nim" / "nimvba-tests"
    nim = getCurrentCompilerExe()
    xvfb = when defined(windows): "" else: findExe("xvfb-run")
  createDir(cacheRoot)
  when not defined(windows):
    sweepStalePrefixes(cacheRoot)
    if stopped(): exitNow(signalStatus())
  var tests: seq[Test]
  var knownNames: seq[string]
  var files: seq[string]
  for f in walkFiles(dir / "t*.nim"): files.add f
  # Windows-only tests; they carry `## Under Wine` to run on other hosts.
  for f in walkFiles(dir / "windows" / "t*.nim"): files.add f
  for f in files:
    let n = f.extractFilename.changeFileExt("")
    if n == "tester":
      continue
    if n in knownNames:
      quit "tester: two tests named " & n & " (tests/ and tests/windows/)", 2
    knownNames.add n
    if names.len > 0 and n notin names:
      continue
    let h = header(f)
    if (defined(windows) and h.notWindows) or (noDisplay and h.display) or
        (noTiming and h.alone) or (onlyTiming and not h.alone):
      continue
    tests.add Test(name: n, file: f, display: h.display, alone: h.alone,
      notWindows: h.notWindows, wine: not defined(windows) and h.underWine)
  tests.sort(proc(a, b: Test): int = cmp(a.name, b.name))
  for n in names:
    if n notin knownNames:
      quit "tester: no test named " & n, 2
  if tests.len == 0:
    quit "tester: no tests to run (check the names and filters)", 2

  let
    wineExe = findExe("wine")
    wineserverExe = findExe("wineserver")
  var crossFlags: seq[string]
  for t in tests.mitems:
    if t.wine:
      if testerRequiredFlags.len > 0:
        t.skip = "the required flags of this run do not apply to a Windows cross-build"
      else:
        var missing: seq[string]
        if findExe("zig").len == 0: missing.add "zig"
        if not compileOnly:
          if wineExe.len == 0: missing.add "wine"
          if wineserverExe.len == 0: missing.add "wineserver"
        if missing.len > 0:
          t.skip = missing.join(", ") & " not found on PATH"
      if t.skip.len == 0 and crossFlags.len == 0:
        # The one definition of the cross flags is in config.nims, beside this folder.
        let flagsCmd = startProcess(nim, workingDir = dir.parentDir,
          args = ["--hints:off", "winFlags"], options = {poStdErrToStdOut})
        let (lines, code) = flagsCmd.readLines
        flagsCmd.close
        if code != 0:
          quit "tester: `nim winFlags` failed with exit " & $code & ":\n" & lines.join("\n"), 1
        crossFlags = lines

  createDir(cacheRoot)
  let cache = createTempDir("run-", "", cacheRoot)
  let build = cache / "build"
  let tempRoot = cache / "tmp"
  let extraFlags = flags.splitFlags & testerRequiredFlags.splitFlags
  createDir(tempRoot)
  for t in tests.mitems:
    t.log = cache / t.name & ".log"

  let winePrefix = tempRoot / ("wineprefix-" & $getCurrentProcessId())
  let wineTemp = tempRoot / "wine"

  proc environment(wine: bool): StringTableRef =
    result = newStringTable(modeCaseSensitive)
    for k, v in envPairs():
      # Wine without DISPLAY is headless, so no window reaches a desktop.
      if k != "WAYLAND_DISPLAY" and not (wine and k == "DISPLAY"): result[k] = v
    if wine:
      result["WINEPREFIX"] = winePrefix
      result["WINEDEBUG"] = "-all"
      # Wine finds the prefix's server in a directory it names under TMPDIR, so every Wine
      # process of this run shares one TMPDIR.
      result["TMPDIR"] = wineTemp

  proc wrapped(name, log, exe: string; args: seq[string]; wine = false): Process =
    # This program again, in --exec mode: it runs exe and saves its output to log, so this
    # loop holds no pipes and never blocks on a test's output.
    let env = environment(wine)
    # VBA declaration generation also uses a temporary file during compilation.
    let temp = createTempDir(name & "-", "", tempRoot)
    for key in ["TMPDIR", "TEMP", "TMP"]:
      if not (wine and key == "TMPDIR"): env[key] = temp
    let mode = if wine: "--exec-direct" else: "--exec"
    startProcess(getAppFilename(), args = @[mode, log, exe] & args, env = env,
      options = {poParentStreams})

  proc binary(t: Test): string =
    build / t.name / t.name.addFileExt(if t.wine: "exe" else: ExeExt)

  proc compile(t: Test): Process =
    var args = @["c", "--hints:off", "--warnings:off", "--nimcache:" & build / t.name,
      "-o:" & t.binary]
    if t.wine:
      # For a Windows target the compile-time getTempDir() of src/nimvba/registry.nim yields
      # `<TMPDIR>\` (`/tmp\` without TMPDIR, outside any writable folder), so its declaration
      # file lands beside this compile's own TMPDIR from `wrapped`, inside tempRoot.
      args.add crossFlags
    else:
      args.add "--cc:" & cCompiler
    when defined(danger):
      args.add "-d:danger"
    elif defined(release):
      args.add "-d:release"
    args.add extraFlags
    args.add t.file
    wrapped(t.name, cache / t.name & ".compile.log", nim, args)

  proc run(t: Test): Process =
    if t.wine:
      wrapped(t.name, t.log, wineExe, @[t.binary], wine = true)
    elif t.display and xvfb.len > 0:
      # Its own virtual display; no WAYLAND_DISPLAY, so no window reaches a desktop.
      wrapped(t.name, t.log, xvfb, @["-a", "-s", "-screen 0 1920x1080x24", t.binary])
    else:
      wrapped(t.name, t.log, t.binary, @[])

  proc killTree(p: Process) =
    when defined(windows):
      discard execCmd("taskkill /T /F /PID " & $p.processID & " >NUL 2>&1")
    else:
      if posix.kill(-p.processID.Pid, SIGKILL) != 0: # --exec mode leads its own group
        p.kill
    discard p.waitForExit

  # Runs `step` for each index, `parallel` at a time; `limit` seconds each (0: none).
  proc runAll(idxs: seq[int]; parallel: int; step: proc(t: Test): Process;
      limit: int): seq[Outcome] =
    result = newSeq[Outcome](tests.len)
    var queue = idxs
    var running: seq[Running]
    while queue.len > 0 or running.len > 0:
      if stopped():
        # Each child leads its own process group, so a signal to the runner's group does
        # not reach it; the cleanup that follows removes its build and TMPDIR.
        for r in running:
          r.p.killTree
          r.p.close
        return result
      while queue.len > 0 and running.len < parallel:
        let i = queue[0]
        queue.delete(0)
        running.add Running(idx: i, p: step(tests[i]), started: epochTime())
      var k = 0
      while k < running.len:
        let r = running[k]
        if not r.p.running:
          result[r.idx] = Outcome(code: r.p.peekExitCode)
          r.p.close
          running.delete(k)
          continue
        if limit > 0 and epochTime() - r.started > limit.float:
          r.p.killTree
          r.p.close
          result[r.idx] = Outcome(code: 124, timedOut: true)
          let f = open(tests[r.idx].log, fmAppend)
          f.write "\n(timed out after " & $limit & "s)\n"
          f.close
          running.delete(k)
          continue
        inc k
      sleep(50)

  # One wineserver for the private prefix, started on the first Wine run and stopped at the
  # end. It runs in the foreground (-f) as this program's child, so its PID is known, and
  # stays up between tests (-p) with the prefix's services.
  var wineServer: Process = nil
  var wineError = ""
  let wineLog = cache / "wineprefix.log"

  proc listening(server: Process): bool =
    # Wine's server moves into its server directory and listens on `socket` there.
    when defined(linux):
      let cwd = "/proc/" & $server.processID & "/cwd"
      var st: Stat
      try:
        result = expandSymlink(cwd).extractFilename.startsWith("server-") and
          stat(cstring(cwd / "socket"), st) == 0 and S_ISSOCK(st.st_mode)
      except OSError:
        result = false
    else:
      result = true

  proc startWine() =
    createDir(winePrefix)
    createDir(wineTemp)
    wineServer = startProcess(wineserverExe, args = ["-f", "-p"], env = environment(true),
      options = {poParentStreams})
    # A Wine client started before the server listens would start a second, detached one.
    let started = epochTime()
    proc inTime(): bool = timeout <= 0 or epochTime() - started < timeout.float
    while wineServer.running and not wineServer.listening and inTime():
      if stopped(): return
      sleep(20)
    if stopped(): return
    if not wineServer.listening:
      wineError = "wineserver did not start for " & winePrefix
      return
    # Create the prefix once; the timeout bounds the server start and this together.
    let boot = wrapped("wineboot", wineLog, wineExe, @["wineboot", "--init"], wine = true)
    while boot.running and inTime():
      if stopped(): break
      sleep(50)
    if stopped():
      if boot.running: boot.killTree
      boot.close
      return
    if boot.running:
      boot.killTree
      wineError = "creating the Wine prefix timed out after " & $timeout & "s"
    elif boot.peekExitCode != 0:
      wineError = "creating the Wine prefix failed with exit " & $boot.peekExitCode
    boot.close

  proc stopWine() =
    let hadServer = wineServer != nil
    if hadServer:
      # `wineserver -k` makes this prefix's server end every process it hosts, then exit.
      # Ending the server by its PID alone leaves those processes running. What remains
      # is stopped by PID or process group, never by name.
      let k = startProcess(wineserverExe, args = ["-k"], env = environment(true),
        options = {poParentStreams})
      let kDeadline = epochTime() + 10
      while k.running and epochTime() < kDeadline:
        sleep(50)
      if k.running: k.kill
      discard k.waitForExit
      k.close
      let sDeadline = epochTime() + 10
      while wineServer.running and epochTime() < sDeadline:
        sleep(50)
      if wineServer.running:
        # By PID, not its process group: the server shares this process's group.
        wineServer.kill
      discard wineServer.waitForExit
      wineServer.close
      wineServer = nil
    when not defined(windows):
      if hadServer or dirExists(winePrefix):
        killRemainder(winePrefix)

  # Compile everything first (the timeout is for running, not compiling); a file that does
  # not compile fails with the compiler's output as its log.
  proc test(idxs: seq[int]; parallel: int): seq[Outcome] =
    result = runAll(idxs, parallel, compile, 0)
    if stopped(): return
    var ok: seq[int]
    for i in idxs:
      if result[i].code == 0: ok.add i
      else: copyFile(cache / tests[i].name & ".compile.log", tests[i].log)
    if compileOnly:
      return
    var runnable: seq[int]
    for i in ok:
      if stopped(): return
      if tests[i].wine and wineServer == nil:
        startWine()
      if stopped(): return
      if tests[i].wine and wineError.len > 0:
        result[i] = Outcome(code: 1)
        let setup = if fileExists(wineLog): readFile(wineLog) else: ""
        writeFile(tests[i].log, setup & "\n" & wineError & "\n")
      else:
        runnable.add i
    let ran = runAll(runnable, parallel, run, timeout)
    if stopped(): return
    for i in runnable: result[i] = ran[i]

  var released = false
  proc release() =
    if not released:
      released = true
      stopWine()
      removeDir(build)
      removeDir(tempRoot)

  proc finish(code: int) {.noreturn.} =
    release()
    when defined(windows):
      quit(code)
    else:
      if code > 127: exitNow(code) else: quit(code)

  # Display tests share one desktop when there is no Xvfb: they run one at a time.
  try:
    var normal, serial: seq[int]
    for i, t in tests:
      if t.skip.len > 0:
        discard
      elif t.alone or (t.display and xvfb.len == 0):
        serial.add i
      else:
        normal.add i
    let t0 = epochTime()
    var outcomes = test(normal, jobs)
    if stopped(): finish(signalStatus())
    let serialOutcomes = test(serial, 1)
    if stopped(): finish(signalStatus())
    for i in serial: outcomes[i] = serialOutcomes[i]

    var failed, flaky: seq[int]
    for i, outcome in outcomes:
      if outcome.code != 0: failed.add i
    let firstOutcomes = outcomes
    proc failLog(t: Test): string = cache / t.name & ".fail.log"
    if failed.len > 0 and not once and not compileOnly:
      if stopped(): finish(signalStatus())
      for i in failed: moveFile(tests[i].log, tests[i].failLog)
      let again = test(failed, 1)
      if stopped(): finish(signalStatus())
      var still: seq[int]
      for i in failed:
        outcomes[i] = again[i]
        if again[i].code == 0: flaky.add i else: still.add i
      failed = still

    proc why(outcome: Outcome): string =
      if outcome.timedOut: "timed out after " & $timeout & "s" else: "exit " & $outcome.code

    proc tail(log: string) =
      let lines = readFile(log).strip.splitLines
      for line in lines[max(0, lines.len - 20) .. ^1]:
        echo "       ", line

    var skipped = 0
    for i, t in tests:
      if t.skip.len > 0:
        echo "SKIP   ", t.name, " (", t.skip, ")"
        inc skipped
      elif i in failed:
        echo "FAIL   ", t.name, " (", why(outcomes[i]), ", log ", t.log, ")"
        tail t.log
        if fileExists(t.failLog):
          echo "       first run: ", why(firstOutcomes[i]), ", log ", t.failLog
          tail t.failLog
      elif i in flaky:
        echo "FLAKY  ", t.name, " (first run ", why(firstOutcomes[i]), ", log ", t.failLog,
          "; passed on retry, log ", t.log, ")"
        tail t.failLog
      else:
        echo (if compileOnly: "BUILT  " else: "PASS   "), t.name
    if stopped(): finish(signalStatus())
    let total = tests.len - skipped
    let skipNote = if skipped > 0: ", " & $skipped & " skipped" else: ""
    if compileOnly:
      echo total - failed.len, " of ", total, " compiled, ", failed.len, " FAILED", skipNote,
        " (", formatFloat(epochTime() - t0, ffDecimal, 1), "s; nothing was run)"
      finish(if failed.len > 0: 1 else: 0)
    echo total - failed.len - flaky.len, " of ", total, " passed, ", failed.len, " FAILED, ",
      flaky.len, " flaky", skipNote, " (", formatFloat(epochTime() - t0, ffDecimal, 1), "s)"
    finish(if failed.len + flaky.len > 0: 1 else: 0)
  finally:
    release()

main()
