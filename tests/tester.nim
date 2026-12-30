## Test runner: compiles and runs every `tests/t*.nim` and `tests/windows/t*.nim` in its
## own process, several at a time, so a crash or leftover state in one file cannot reach
## another and a failure names its file. Works the same on Linux and Windows (no shell
## tools). Test names are file names without `.nim` and must be unique across both folders.
##
##   nim test [names] [options]
##   nim test all [options]   # no test name: options follow the word `all`
##   nim c -r tests/tester.nim [names] [options]
##
## Options:
##   --jobs:N          parallel files, N >= 1 (default: half the cores)
##                     one at a time while less than NIM_DEV_MIN_GB (6) GB is available (Linux)
##   --timeout:S       seconds before a file counts as hung, S >= 0 (default 900).
##                     --timeout:0 turns the limit off
##   --flags:'...'     extra compiler flags for every file, excluding -r, --r,
##                     --run and a single-dash word whose letters before ':' or
##                     '=' include r (case is ignored)
##                     --flags:'--path:"dir with space"' keeps the path in one argument
##                     bad numbers, open quotes and run switches exit with status 2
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
## All Wine runs of one invocation share a private prefix (WINEPREFIX) under its temporary
## directory, one TMPDIR (Wine finds the prefix's server through it) and a wineserver the
## runner starts for it, with WINEDEBUG=-all and no DISPLAY: Wine needs no display.
## WINEDLLOVERRIDES holds `winedbg.exe=d` (after any value it already had, separated by `;`):
## Wine's crash debugger is off, so a crashing program ends with its exception code under any
## Wine version instead of looking like a normal exit. The timeout
## kills the test's process group. At the end, on a stop (below), and when the runner dies from
## an unhandled exception, it stops that server with `wineserver -k` for this prefix, then by
## PID or process group for what remains (never by name), and removes the prefix. On Linux,
## even if SIGKILL ends the runner, its step wrappers die with it and kill their process
## groups (a process that leaves its group with its own setsid survives). A detached helper
## started before Wine setup takes over Wine cleanup in that case. It
## stops that run's server and Wine processes, removes its prefix and TMPDIR once idle,
## and keeps the logs. If the helper cannot start or does not become ready,
## every Wine test fails with that reason and the other tests still run.
## Cleanup errors go to `winecleanup.log` in the run
## directory. A failure to open that log is an early exit on the readiness pipe, not a
## missing log. The prefix is
## `nim/nimvba-tests/run-*/tmp/wineprefix` under XDG_CACHE_HOME (else the temp directory).
## A failing file is retried once unless `--once` is set. The first failure is saved
## as `<name>.fail.log`, and the retry writes `<name>.log`. A successful retry is
## reported as FLAKY. The runner prints "N of M passed, K FAILED, F flaky" (with
## ", S skipped" when files were skipped) and exits with status 1 for failures and flaky
## tests, or 2 for invalid or empty selections.
## Each invocation gets its own build and log directories. Every compile and run gets a fresh
## temporary directory through TMPDIR, TMP, and TEMP (Wine runs share one TMPDIR, see above).
## The runner removes those directories at the end and when it dies from an unhandled
## exception. A stop, on Linux only: when the runner or its process group receives SIGTERM,
## SIGINT or SIGHUP (Ctrl-C and `timeout` signal the group), the handler only stores the signal
## number; the main loop then kills the process group of every running compile and test (each
## `--exec` child leads its own, so the group signal does not reach it), removes those
## directories and exits with status 128 + the signal. On Linux, `nim test` and `nim asan`
## pass the outer Nim PID and start time privately. At startup and on each wait tick, including
## Wine setup, a missing, zombie or reused PID requests the same stop as SIGTERM (143) unless
## another signal arrived first. An ignored signal leaves Nim alive. A direct run has no watch.
## Test builds inherit the runner's build mode and C compiler (Zig for `## Under Wine`) before
## applying `--flags`. The `nim asan` task supplies required sanitizer flags that are applied after
## `--flags`. Compilers and tests receive these flags in order through NIM_TEST_FLAGS
## for nested builds. The runner replaces any inherited value with one shell-quoted
## command line. `quoteShellCommand` uses POSIX quoting on Linux and Windows quoting on Windows.
## The runner replaces `NIM_TEST_TIMEOUT` with the test's time limit in seconds (0 for none).
## A process stopped by the runner's deadline is reported as timed out. A test
## that returns status 124 is reported as "exit 124".
## When a run passes its time limit the runner prints, flushed, `LIMIT  run <name> passed its
## limit of <s>s; stopping it` before the kill; with CI or GITHUB_ACTIONS set it prints
## `START  compile <name>` and `START  run <name>` as each step starts. Compiles have no limit.
## The kill is bounded: on Windows `taskkill /T /F /PID <pid>` (an argument list; its output
## goes to `kill-<pid>.log` in the run's directory), elsewhere SIGKILL to the step's process
## group. After 5 s the runner tries to end the wrapper alone (TerminateProcess, SIGKILL).
## On Linux the compiler or native test launched directly by the wrapper dies with it,
## but further descendants may survive. A wrapper still running 5 s after the fallback
## is reported as "timed out after <s>s and could not be stopped" and the runner goes on
## without it. A directory the runner cannot remove at the end (on Windows such a process
## keeps its files) is named and left.

import
  std/[algorithm, os, osproc, parseopt, parseutils, strtabs, strutils, tempfiles, times]
when defined(windows):
  import std/streams
else:
  import std/posix
when defined(linux):
  import std/monotimes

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

  proc killRemainder(prefix: string): bool =
    ## Stop whatever of this prefix is still up, by PID and by process group when that
    ## pid leads one. Report whether any process matched.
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
              result = true
              discard posix.kill(-pid.Pid, SIGKILL)
              discard posix.kill(pid.Pid, SIGKILL)

when defined(linux):
  let owner = getEnv("NIMVBA_TEST_OWNER")
  delEnv("NIMVBA_TEST_OWNER")

  let separator = owner.find(':')
  let ownerPid = owner.substr(0, separator - 1)
  let ownerStart = owner.substr(separator + 1)

  proc ownerAlive(): bool =
    # /proc/PID/stat fields 3 (state) and 22 (start time) follow the last ')'.
    try:
      let stat = readFile("/proc/" & $parseInt(ownerPid) & "/stat")
      let fields = stat.substr(stat.rfind(')') + 2).splitWhitespace()
      result = fields[0] != "Z" and fields[19] == ownerStart
    except IOError, OSError, ValueError:
      result = false

  proc checkOwner() =
    if owner.len > 0 and not ownerAlive():
      # Let the same handler keep the first signal even if one arrives during the read.
      discard posix.raise(SIGTERM)

proc waitTick(ms: int) =
  sleep(ms)
  when defined(linux):
    checkOwner()

template stopped(): bool =
  when defined(windows):
    false
  else:
    stopSig != 0

template signalStatus(): int =
  when defined(windows):
    0
  else:
    128 + int(stopSig)

type
  Test = object
    name, file, log: string
    skip: string ## why the file is neither compiled nor run; empty when it is
    display, alone, notWindows: bool
    wine: bool ## marked `## Under Wine` on a host other than Windows

  Running = object
    idx: int
    p: Process
    started: float

  Outcome = object
    code: int
    timedOut: bool
    unstopped: bool ## still running after the kill and the bounded waits

const cCompiler =
  when defined(clang):
    "clang"
  elif defined(vcc):
    "vcc"
  elif defined(clang_cl):
    "clang_cl"
  elif defined(switch_gcc):
    "switch_gcc"
  elif defined(llvm_gcc):
    "llvm_gcc"
  elif defined(bcc):
    "bcc"
  elif defined(tcc):
    "tcc"
  elif defined(env):
    "env"
  elif defined(icl):
    "icl"
  elif defined(icc):
    "icc"
  elif defined(hipcc):
    "hipcc"
  elif defined(nvcc):
    "nvcc"
  else:
    "gcc"

const testerRequiredFlags {.strdefine.} = ""

# For the runner's own tests: the compiler of test files (default: the one that built the
# runner), and how many kill attempts of a stopped step do nothing (1: the tree kill,
# 2: also the fallback).
const testerNim {.strdefine.} = ""
const testerSkipKills {.intdefine.} = 0
const testerCleanupHold {.booldefine.} = false
const testerCleanupFail {.booldefine.} = false
const testerCleanupNoPipes {.booldefine.} = false

const killWait = 5 # seconds a process may take to end after each kill attempt

proc exitsWithin(p: Process, seconds: int): bool =
  let deadline = epochTime() + seconds.float
  while p.running and epochTime() < deadline:
    waitTick(50)
  result = not p.running

when defined(linux):
  const
    wineCleanupArg = "--wine-cleanup"
    wineCleanupReady = 'R'
    wineCleanupRelease = 'D'

  proc readPipe(fd: cint): int =
    var message: char
    while true:
      let count = posix.read(fd, addr message, 1)
      if count == 1:
        return ord(message)
      if count == 0:
        return -1
      if osLastError().cint != EINTR:
        raiseOSError(osLastError())

  proc drainPipe(fd: cint): string =
    var buf: array[512, char]
    while true:
      var pfd = TPollfd(fd: fd, events: POLLIN)
      let ready = poll(addr pfd, 1, 50)
      if ready < 0 and osLastError().cint != EINTR:
        break
      elif ready == 0:
        break
      elif ready > 0:
        let count = posix.read(fd, addr buf[0], buf.len)
        if count <= 0:
          break
        for i in 0 ..< count.int:
          result.add buf[i]

  proc wineCleanupMode() =
    let cache = paramStr(2)
    let prefix = cache / "tmp" / "wineprefix"
    let temp = cache / "tmp" / "wine"
    var log: File = nil
    defer:
      if log != nil:
        log.close()
    try:
      log = open(cache / "winecleanup.log", fmAppend)
      if setsid() == -1:
        raiseOSError(osLastError(), "detaching Wine cleanup helper")
      if dup2(log.getFileHandle, STDERR_FILENO) < 0:
        raiseOSError(osLastError())
      putEnv("WINEPREFIX", prefix)
      when testerCleanupHold:
        # Readiness is 5 s. A test build stays here so the helper never becomes ready.
        log.writeLine("cleanup helper not signalling ready")
        log.flushFile()
        sleep(60_000)
      var ready = wineCleanupReady
      if posix.write(STDOUT_FILENO, addr ready, 1) != 1:
        raiseOSError(osLastError())
      let released = readPipe(STDIN_FILENO) == ord(wineCleanupRelease)
      # Release starts normal teardown. Wait for the writer to close so a death during
      # that teardown still leaves the helper responsible for any remaining Wine state.
      if released:
        discard readPipe(STDIN_FILENO)
      when testerCleanupFail:
        # A test build fails the helper after its release, as a removal failure would.
        raise newException(IOError, "cleanup failure injected by the test build")
      if not released or dirExists(prefix) or dirExists(temp):
        if dup2(log.getFileHandle, STDOUT_FILENO) < 0:
          raiseOSError(osLastError())
        if dirExists(prefix):
          try:
            let k = startProcess(
              findExe("wineserver"), args = ["-k"], options = {poParentStreams}
            )
            defer:
              k.close()
            if not k.exitsWithin(killWait):
              k.kill()
              discard k.exitsWithin(killWait)
              log.writeLine("wineserver -k timed out for " & prefix)
            elif k.peekExitCode() != 0:
              log.writeLine(
                "wineserver -k exited " & $k.peekExitCode() & " for " & prefix
              )
          except CatchableError as e:
            log.writeLine("wineserver -k failed for " & prefix & ": " & e.msg)
        let deadline = getMonoTime() + initDuration(seconds = killWait)
        while killRemainder(prefix):
          if getMonoTime() >= deadline:
            raise newException(IOError, "processes still alive for " & prefix)
          sleep(50)
        log.flushFile()
        removeDir(prefix)
        removeDir(temp)
    except CatchableError as e:
      let line = "tester: Wine cleanup failed for " & prefix & ": " & e.msg
      if log != nil:
        log.writeLine(line)
        log.flushFile()
      else:
        # stdout is the readiness pipe until the runner has seen the ready byte.
        stdout.writeLine(line)
        stdout.flushFile()
      quit 1

  proc startWineCleanup(cache: string, env: StringTableRef): Process =
    # The helper sets this in its own environment after exec, so the runner's sweep of
    # /proc/PID/environ cannot mistake it for a Wine process during normal teardown.
    env.del("WINEPREFIX")
    when testerCleanupNoPipes:
      # A test build fails as a process out of descriptors does when it makes the pipes.
      raiseOSError(OSErrorCode(EMFILE), "creating the Wine cleanup helper's pipes")
    let p = startProcess(
      getAppFilename(),
      args = [wineCleanupArg, cache],
      env = env,
      options = {poStdErrToStdOut},
    )
    try:
      # Only the runner may hold the writer. In particular, the server and Wine step
      # wrappers must not inherit it when they exec.
      for fd in [p.inputHandle.cint, p.outputHandle.cint]:
        if fcntl(fd, F_SETFD, FD_CLOEXEC) == -1:
          raiseOSError(osLastError())
      var fd = TPollfd(fd: p.outputHandle.cint, events: POLLIN)
      let deadline = getMonoTime() + initDuration(seconds = killWait)
      var early = ""
      var failed = false
      while not stopped() and getMonoTime() < deadline:
        if poll(addr fd, 1, 50) > 0:
          let n = readPipe(fd.fd)
          if n == ord(wineCleanupReady):
            result = p
            return
          failed = true
          if n >= 0:
            early.add char(n)
          break
        checkOwner()
      if not stopped() and (failed or not p.running):
        discard p.exitsWithin(1)
        early.add drainPipe(fd.fd)
        raise newException(IOError, "Wine cleanup helper exited early: " & early.strip)
      if not stopped():
        raise newException(
          IOError,
          "Wine cleanup helper did not become ready. See " & cache / "winecleanup.log",
        )
    finally:
      if result == nil:
        if p.running:
          p.kill()
        discard p.exitsWithin(killWait)
        p.close()

proc say(line: string) =
  ## A line that is in the log at once, also when the runner is stopped from outside.
  stdout.writeLine line
  stdout.flushFile

proc header(f: string): tuple[display, alone, notWindows, underWine: bool] =
  for line in lines(f):
    if not line.startsWith("##"):
      break
    let l = line.toLowerAscii
    if l.startsWith("## needs display"):
      result.display = true
    if l.startsWith("## runs alone"):
      result.alone = true
    if l.startsWith("## not on windows"):
      result.notWindows = true
    if l.startsWith("## under wine"):
      result.underWine = true

proc optionError(message: string) {.noreturn.} =
  quit "tester: " & message.multiReplace(("\r", "\\r"), ("\n", "\\n")), 2

proc wholeNumber(name, value: string, minimum: int): int =
  try:
    result = parseInt(value)
  except ValueError:
    optionError(name & " needs a whole number, not '" & value & "'")
  if result < minimum:
    optionError(name & " needs " & $minimum & " or more, not " & value)

proc optionName(kind: CmdLineKind, key: string): string =
  if kind == cmdShortOption:
    "-" & key
  else:
    "--" & key

proc shortOfMemory(leastGb: int): bool =
  ## Whether less than `leastGb` GB is available on the machine. False where
  ## /proc/meminfo is not there.
  try:
    for line in lines("/proc/meminfo"):
      if line.startsWith("MemAvailable:"):
        # In GB, rounded down: a huge `leastGb` cannot overflow.
        return parseInt(line.splitWhitespace[1]) div (1024 * 1024) < leastGb
  except IOError, ValueError:
    discard

proc splitFlags(s: string): seq[string] =
  # Quotes may start anywhere in a word. Keep backslashes as written for Windows paths.
  var word = ""
  var inWord = false
  var quote = '\0'
  for ch in s:
    if quote != '\0':
      if ch == quote:
        quote = '\0'
      else:
        word.add ch
    elif ch in {'\'', '"'}:
      quote = ch
      inWord = true
    elif ch in Whitespace:
      if inWord:
        result.add word
      word = ""
      inWord = false
    else:
      word.add ch
      inWord = true
  if quote != '\0':
    optionError("--flags has an unterminated quote: " & s)
  if inWord:
    result.add word

proc compilerFlags(value: string): seq[string] =
  result = value.splitFlags
  for flag in result:
    var switchName = ""
    discard parseUntil(flag, switchName, {':', '='})
    let bundledRun =
      switchName.len >= 2 and switchName[0] == '-' and switchName[1] != '-' and
      ('r' in switchName or 'R' in switchName)
    if bundledRun or switchName.normalize() in ["-r", "--r", "--run"]:
      optionError(
        "--flags must not contain " & flag & ": the tester runs the tests itself"
      )

when defined(linux):
  proc prctl(option: cint): cint {.importc, cdecl, header: "<sys/prctl.h>", varargs.}
  var PR_SET_PDEATHSIG {.importc, header: "<sys/prctl.h>".}: cint
  # These test builds request an invalid signal in the wrapper or in its child.
  const testerFailPrctl {.booldefine.} = false
  const testerFailChildPrctl {.booldefine.} = false

  proc dieWithParent(parent: string, sig: cint) =
    ## Linux watches the launching thread, so keep launches on the runner's main thread.
    ## The parent can die before prctl, even before startup. Check its supplied PID after
    ## arming the signal. A test cannot deterministically hit that race.
    if prctl(PR_SET_PDEATHSIG, sig.culong) != 0:
      raise newException(
        OSError, "setting the parent-death signal: " & osErrorMsg(osLastError())
      )
    if $getppid() != parent:
      quit 1

  proc killOwnGroup(sig: cint) {.noconv, gcsafe, raises: [], stackTrace: off.} =
    # The wrapper's parent-death signal. The wrapper leads its group (setsid), which holds
    # everything the step started that did not leave it: xvfb-run, Xvfb, the test. The kill
    # ends the wrapper too; _exit only if it failed.
    discard posix.kill(-getpid(), SIGKILL)
    posix.exitnow(1)

  proc execChild() =
    ## Arm the signal in the wrapper's child because fork clears it. A normal exec
    ## preserves the signal and the child's PID. Report request failures to stderr.
    try:
      dieWithParent(paramStr(2), when testerFailChildPrctl: 1000 else: SIGKILL)
    except OSError as e:
      stderr.writeLine "tester --exec-child: ", e.msg
      quit 1
    let args = allocCStringArray(commandLineParams()[2 ..^ 1])
    defer:
      deallocCStringArray(args)
    discard execv(args[0], args)
    raiseOSError(osLastError(), paramStr(3))

proc execMode() =
  ## tester --exec <log> <exe> [args]: run exe, save stdout and stderr to log, and exit
  ## with its exit code. On POSIX it first leads a new process group, so a timeout can kill
  ## the whole tree (xvfb-run, Xvfb, the test). On Linux it kills that group when the
  ## runner dies. A failed parent-death request by the wrapper or its child ends the
  ## step with the reason in log.
  ## tester --exec-direct ... (POSIX): the same, but exe writes straight into log and the
  ## run ends when exe exits. Wine leaves background processes (services.exe, explorer.exe)
  ## that inherit its output; through a pipe they would hold the run open until they end.
  ## On Windows --exec reads only what the pipe holds and ends once exe has ended.
  when not defined(windows):
    discard setsid()
  let log = paramStr(2)
  let f = open(log, fmWrite)
  when defined(linux):
    # SIGTERM, caught: fork clears the signal for xvfb-run's children (Xvfb, the test), so
    # the handler kills this wrapper's whole group when the runner dies. sigaction cannot
    # fail for SIGTERM. A failed prctl ends the step with its reason in the log.
    var action: Sigaction
    action.sa_handler = killOwnGroup
    discard sigemptyset(action.sa_mask)
    discard sigaction(SIGTERM, action)
    try:
      dieWithParent(
        getEnv("NIMVBA_TEST_PARENT"), when testerFailPrctl: 1000 else: SIGTERM
      )
    except OSError as e:
      f.writeLine "tester --exec: ", e.msg
      f.close
      quit 1
    delEnv("NIMVBA_TEST_PARENT")
    let exe = getAppFilename()
    var args = @["--exec-child", $getpid(), paramStr(3)]
  else:
    let exe = paramStr(3)
    var args: seq[string] = @[]
  for i in 4 .. paramCount():
    args.add paramStr(i)
  when not defined(windows):
    if paramStr(1) == "--exec-direct":
      discard dup2(f.getFileHandle, STDOUT_FILENO)
      discard dup2(f.getFileHandle, STDERR_FILENO)
      quit startProcess(exe, args = args, options = {poParentStreams}).waitForExit
  let p = startProcess(exe, args = args, options = {poStdErrToStdOut})
  # Written as it arrives (read() returns what is there), so a test killed for hanging still
  # leaves what it printed before it hung.
  var buf = newString(4096)
  when defined(windows):
    # A read waits until every holder of the pipe closes it, and a process the test started
    # can hold it after the test ends: read only what is there, and stop once exe has ended.
    while true:
      let exited = not p.running
      if p.hasData:
        let n = p.outputStream.readData(buf[0].addr, buf.len)
        if n <= 0:
          break
        f.write buf[0 ..< n]
        f.flushFile
      elif exited:
        break
      else:
        sleep(20)
  else:
    while true:
      let n = posix.read(p.outputHandle.cint, buf[0].addr, buf.len)
      if n <= 0:
        break
      f.write buf[0 ..< n]
      f.flushFile
  let code = p.waitForExit
  p.close
  f.close
  quit code

proc main() =
  when defined(linux):
    if paramCount() >= 3 and paramStr(1) == "--exec-child":
      execChild()
    if paramCount() == 2 and paramStr(1) == wineCleanupArg:
      wineCleanupMode()
      return
  if paramCount() >= 3 and paramStr(1) in ["--exec", "--exec-direct"]:
    execMode()
  when not defined(windows):
    installStopHandlers()
  when defined(linux):
    checkOwner()
    if stopped():
      exitNow(signalStatus())
  var
    jobs = max(1, countProcessors() div 2)
    flags: seq[string] = @[]
    timeout = 900
    noDisplay, noTiming, onlyTiming, once, compileOnly = false
    names: seq[string]
  for kind, key, val in getopt():
    case kind
    of cmdLongOption, cmdShortOption:
      case key
      of "jobs", "j":
        jobs = wholeNumber(optionName(kind, key), val, 1)
      of "flags":
        flags = compilerFlags(val)
      of "timeout":
        timeout = wholeNumber(optionName(kind, key), val, 0)
      of "no-display":
        noDisplay = true
      of "no-timing":
        noTiming = true
      of "only-timing":
        onlyTiming = true
      of "once":
        once = true
      of "compile-only":
        compileOnly = true
      else:
        quit "tester: unknown option --" & key, 2
    of cmdArgument:
      names.add key.extractFilename.changeFileExt("")
    of cmdEnd:
      discard
  let leastGb = wholeNumber("NIM_DEV_MIN_GB", getEnv("NIM_DEV_MIN_GB", "6"), 0)

  let
    dir = currentSourcePath().parentDir
    cacheRoot =
      absolutePath(getEnv("XDG_CACHE_HOME", getTempDir())) / "nim" / "nimvba-tests"
    nim =
      if testerNim.len > 0:
        testerNim
      else:
        getCurrentCompilerExe()
    xvfb =
      when defined(windows):
        ""
      else:
        findExe("xvfb-run")
    ci = existsEnv("CI") or existsEnv("GITHUB_ACTIONS")
  createDir(cacheRoot)
  var tests: seq[Test]
  var knownNames: seq[string]
  var files: seq[string]
  for f in walkFiles(dir / "t*.nim"):
    files.add f
  # Windows-only tests; they carry `## Under Wine` to run on other hosts.
  for f in walkFiles(dir / "windows" / "t*.nim"):
    files.add f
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
    tests.add Test(
      name: n,
      file: f,
      display: h.display,
      alone: h.alone,
      notWindows: h.notWindows,
      wine: not defined(windows) and h.underWine,
    )
  tests.sort(
    proc(a, b: Test): int =
      cmp(a.name, b.name)
  )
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
        if findExe("zig").len == 0:
          missing.add "zig"
        if not compileOnly:
          if wineExe.len == 0:
            missing.add "wine"
          if wineserverExe.len == 0:
            missing.add "wineserver"
        if missing.len > 0:
          t.skip = missing.join(", ") & " not found on PATH"
      if t.skip.len == 0 and crossFlags.len == 0:
        # The one definition of the cross flags is in config.nims, beside this folder.
        let flagsCmd = startProcess(
          nim,
          workingDir = dir.parentDir,
          args = ["--hints:off", "winFlags"],
          options = {poStdErrToStdOut},
        )
        let (lines, code) = flagsCmd.readLines
        flagsCmd.close
        if code != 0:
          quit "tester: `nim winFlags` failed with exit " & $code & ":\n" &
            lines.join("\n"), 1
        crossFlags = lines

  createDir(cacheRoot)
  let cache = createTempDir("run-", "", cacheRoot)
  let build = cache / "build"
  let tempRoot = cache / "tmp"
  let extraFlags = flags & testerRequiredFlags.splitFlags
  createDir(tempRoot)
  for t in tests.mitems:
    t.log = cache / t.name & ".log"

  let winePrefix = tempRoot / "wineprefix"
  let wineTemp = tempRoot / "wine"

  proc environment(wine: bool): StringTableRef =
    result = newStringTable(modeCaseSensitive)
    for k, v in envPairs():
      # Wine without DISPLAY is headless, so no window reaches a desktop.
      if k != "WAYLAND_DISPLAY" and not (wine and k == "DISPLAY"):
        result[k] = v
    if wine:
      result["WINEPREFIX"] = winePrefix
      result["WINEDEBUG"] = "-all"
      # Wine's crash debugger off: Wine 9 starts winedbg on an unhandled exception and the
      # crashed program then looks like a normal exit. Keep what the variable already holds.
      let overrides = getEnv("WINEDLLOVERRIDES")
      result["WINEDLLOVERRIDES"] =
        (if overrides.len > 0: overrides & ";" else: "") & "winedbg.exe=d"
      # Wine finds the prefix's server in a directory it names under TMPDIR, so every Wine
      # process of this run shares one TMPDIR.
      result["TMPDIR"] = wineTemp

  proc effectiveFlags(wine: bool): seq[string] =
    if wine:
      result.add crossFlags
    else:
      result.add "--cc:" & cCompiler
    when defined(danger):
      result.add "-d:danger"
    elif defined(release):
      result.add "-d:release"
    result.add extraFlags

  proc wrapped(
      name: string,
      flags: seq[string],
      log, exe: string,
      args: seq[string],
      wine = false,
  ): Process =
    # This program again, in --exec mode: it runs exe and saves its output to log, so this
    # loop holds no pipes and never blocks on a test's output.
    let env = environment(wine)
    when defined(linux):
      env["NIMVBA_TEST_PARENT"] = $getpid()
    env["NIM_TEST_FLAGS"] = quoteShellCommand(flags)
    env["NIM_TEST_TIMEOUT"] = $timeout
    # VBA declaration generation also uses a temporary file during compilation.
    let temp = createTempDir(name & "-", "", tempRoot)
    for key in ["TMPDIR", "TEMP", "TMP"]:
      if not (wine and key == "TMPDIR"):
        env[key] = temp
    let mode = if wine: "--exec-direct" else: "--exec"
    startProcess(
      getAppFilename(),
      args = @[mode, log, exe] & args,
      env = env,
      options = {poParentStreams},
    )

  proc binary(t: Test): string =
    build / t.name / t.name.addFileExt(if t.wine: "exe" else: ExeExt)

  proc compile(t: Test): Process =
    var args = @[
      "c",
      "--hints:off",
      "--warnings:off",
      "--nimcache:" & build / t.name,
      "-o:" & t.binary,
    ]
    let flags = effectiveFlags(t.wine)
    args.add flags
    args.add t.file
    wrapped(t.name, flags, cache / t.name & ".compile.log", nim, args)

  proc run(t: Test): Process =
    let flags = effectiveFlags(t.wine)
    if t.wine:
      wrapped(t.name, flags, t.log, wineExe, @[t.binary], wine = true)
    elif t.display and xvfb.len > 0:
      # Its own virtual display; no WAYLAND_DISPLAY, so no window reaches a desktop.
      wrapped(
        t.name, flags, t.log, xvfb, @["-a", "-s", "-screen 0 1920x1080x24", t.binary]
      )
    else:
      wrapped(t.name, flags, t.log, t.binary, @[])

  proc killTree(p: Process): bool =
    ## Kills p and what it started. False when p still runs after the kill, its fallback
    ## and their bounded waits: the caller goes on without it.
    if testerSkipKills < 1:
      when defined(windows):
        # An argument list: no shell reads it. Its output goes to a log in the cache.
        let k = startProcess(
          getAppFilename(),
          args = [
            "--exec",
            cache / "kill-" & $p.processID & ".log",
            "taskkill",
            "/T",
            "/F",
            "/PID",
            $p.processID,
          ],
          options = {poParentStreams},
        )
        if not k.exitsWithin(killWait):
          k.kill
        k.close
      else:
        if posix.kill(-p.processID.Pid, SIGKILL) != 0: # --exec mode leads its own group
          p.kill
    result = p.exitsWithin(killWait)
    if not result:
      # TerminateProcess on Windows, SIGKILL elsewhere. On Linux the direct child dies too.
      if testerSkipKills < 2:
        p.kill
      result = p.exitsWithin(killWait)

  # Runs `step` for each index, `parallel` at a time; `limit` seconds each (0: none).
  # `label` names the step in the lines it prints.
  proc runAll(
      idxs: seq[int],
      parallel: int,
      step: proc(t: Test): Process,
      label: string,
      limit: int,
  ): seq[Outcome] =
    result = newSeq[Outcome](tests.len)
    var queue = idxs
    var running: seq[Running]
    while queue.len > 0 or running.len > 0:
      if stopped():
        # Each child leads its own process group, so a signal to the runner's group does
        # not reach it; the cleanup that follows removes its build and TMPDIR.
        for r in running:
          discard r.p.killTree
          r.p.close
        return result
      # Short of memory: one at a time, so several runners at once cannot fill the machine.
      while queue.len > 0 and running.len < parallel and
          (running.len == 0 or not shortOfMemory(leastGb)):
        let i = queue[0]
        queue.delete(0)
        if ci:
          say "START  " & label & " " & tests[i].name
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
          let what = label & " " & tests[r.idx].name
          say "LIMIT  " & what & " passed its limit of " & $limit & "s; stopping it"
          let ended = r.p.killTree
          r.p.close
          result[r.idx] = Outcome(code: 124, timedOut: true, unstopped: not ended)
          let f = open(tests[r.idx].log, fmAppend)
          f.write "\n(timed out after " & $limit & "s" &
            (if ended: "" else: "; could not be stopped") & ")\n"
          f.close
          if not ended:
            say "LIMIT  " & what & " could not be stopped; going on without it"
          running.delete(k)
          continue
        inc k
      waitTick(50)

  # One wineserver for the private prefix, started on the first Wine run and stopped at the
  # end. It runs in the foreground (-f) as this program's child, so its PID is known, and
  # stays up between tests (-p) with the prefix's services.
  var wineServer: Process = nil
  when defined(linux):
    var wineCleanup: Process = nil
  var wineError = ""
  let wineLog = cache / "wineprefix.log"

  proc listening(server: Process): bool =
    # Wine's server moves into its server directory and listens on `socket` there.
    when defined(linux):
      let cwd = "/proc/" & $server.processID & "/cwd"
      var st: Stat
      try:
        result =
          expandSymlink(cwd).extractFilename.startsWith("server-") and
          stat(cstring(cwd / "socket"), st) == 0 and S_ISSOCK(st.st_mode)
      except OSError:
        result = false
    else:
      result = true

  proc startWine() =
    when defined(linux):
      try:
        wineCleanup = startWineCleanup(cache, environment(true))
      except IOError as e:
        wineError = e.msg
        return
      except OSError as e:
        wineError = e.msg
        return
      if stopped():
        return
    createDir(winePrefix)
    createDir(wineTemp)
    wineServer = startProcess(
      wineserverExe,
      args = ["-f", "-p"],
      env = environment(true),
      options = {poParentStreams},
    )
    # A Wine client started before the server listens would start a second, detached one.
    let started = epochTime()
    proc inTime(): bool =
      timeout <= 0 or epochTime() - started < timeout.float

    while wineServer.running and not wineServer.listening and inTime():
      if stopped():
        return
      waitTick(20)
    if stopped():
      return
    if not wineServer.listening:
      wineError = "wineserver did not start for " & winePrefix
      return
    # Create the prefix once; the timeout bounds the server start and this together.
    let boot = wrapped(
      "wineboot",
      effectiveFlags(true),
      wineLog,
      wineExe,
      @["wineboot", "--init"],
      wine = true,
    )
    while boot.running and inTime():
      if stopped():
        break
      waitTick(50)
    if stopped():
      if boot.running:
        discard boot.killTree
      boot.close
      return
    if boot.running:
      discard boot.killTree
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
      let k = startProcess(
        wineserverExe,
        args = ["-k"],
        env = environment(true),
        options = {poParentStreams},
      )
      let kDeadline = epochTime() + 10
      while k.running and epochTime() < kDeadline:
        waitTick(50)
      if k.running:
        k.kill
      discard k.waitForExit
      k.close
      let sDeadline = epochTime() + 10
      while wineServer.running and epochTime() < sDeadline:
        waitTick(50)
      if wineServer.running:
        # By PID, not its process group: the server shares this process's group.
        wineServer.kill
      discard wineServer.waitForExit
      wineServer.close
      wineServer = nil
    when not defined(windows):
      if hadServer or dirExists(winePrefix):
        discard killRemainder(winePrefix)

  # Compile everything first (the timeout is for running, not compiling); a file that does
  # not compile fails with the compiler's output as its log.
  proc test(idxs: seq[int], parallel: int): seq[Outcome] =
    result = runAll(idxs, parallel, compile, "compile", 0)
    if stopped():
      return
    var ok: seq[int]
    for i in idxs:
      if result[i].code == 0:
        ok.add i
      else:
        copyFile(cache / tests[i].name & ".compile.log", tests[i].log)
    if compileOnly:
      return
    var runnable: seq[int]
    for i in ok:
      if stopped():
        return
      if tests[i].wine and wineServer == nil and wineError.len == 0:
        startWine()
      if stopped():
        return
      if tests[i].wine and wineError.len > 0:
        result[i] = Outcome(code: 1)
        let setup =
          if fileExists(wineLog):
            readFile(wineLog)
          else:
            ""
        writeFile(tests[i].log, setup & "\n" & wineError & "\n")
      else:
        runnable.add i
    let ran = runAll(runnable, parallel, run, "run", timeout)
    if stopped():
      return
    for i in runnable:
      result[i] = ran[i]

  var released = false
  proc release() =
    if not released:
      released = true
      when defined(linux):
        if wineCleanup != nil:
          var message = wineCleanupRelease
          discard posix.write(wineCleanup.inputHandle.cint, addr message, 1)
        defer:
          if wineCleanup != nil:
            wineCleanup.close()
            discard wineCleanup.exitsWithin(killWait)
      stopWine()
      for d in [build, tempRoot]:
        try:
          removeDir(d)
        except OSError as e:
          # On Windows a process the runner could not stop keeps its files.
          say "tester: could not remove " & d & ": " & e.msg

  proc finish(code = 0) {.noreturn.} =
    release()
    # A stop can arrive during the final Wine waits.
    when not defined(windows):
      if stopped():
        exitNow(signalStatus())
    quit(code)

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
    if stopped():
      finish()
    let serialOutcomes = test(serial, 1)
    if stopped():
      finish()
    for i in serial:
      outcomes[i] = serialOutcomes[i]

    var failed, flaky: seq[int]
    for i, outcome in outcomes:
      if outcome.code != 0:
        failed.add i
    let firstOutcomes = outcomes
    proc failLog(t: Test): string =
      cache / t.name & ".fail.log"

    if failed.len > 0 and not once and not compileOnly:
      if stopped():
        finish()
      for i in failed:
        moveFile(tests[i].log, tests[i].failLog)
      let again = test(failed, 1)
      if stopped():
        finish()
      var still: seq[int]
      for i in failed:
        outcomes[i] = again[i]
        if again[i].code == 0:
          flaky.add i
        else:
          still.add i
      failed = still

    proc why(outcome: Outcome): string =
      if outcome.unstopped:
        "timed out after " & $timeout & "s and could not be stopped"
      elif outcome.timedOut:
        "timed out after " & $timeout & "s"
      else:
        "exit " & $outcome.code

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
        echo "FLAKY  ",
          t.name,
          " (first run ",
          why(firstOutcomes[i]),
          ", log ",
          t.failLog,
          "; passed on retry, log ",
          t.log,
          ")"
        tail t.failLog
      else:
        echo (if compileOnly: "BUILT  " else: "PASS   "), t.name
    if stopped():
      finish()
    let total = tests.len - skipped
    let skipNote =
      if skipped > 0:
        ", " & $skipped & " skipped"
      else:
        ""
    if compileOnly:
      echo total - failed.len,
        " of ",
        total,
        " compiled, ",
        failed.len,
        " FAILED",
        skipNote,
        " (",
        formatFloat(epochTime() - t0, ffDecimal, 1),
        "s; nothing was run)"
      finish(if failed.len > 0: 1 else: 0)
    echo total - failed.len - flaky.len,
      " of ",
      total,
      " passed, ",
      failed.len,
      " FAILED, ",
      flaky.len,
      " flaky",
      skipNote,
      " (",
      formatFloat(epochTime() - t0, ffDecimal, 1),
      "s)"
    finish(if failed.len + flaky.len > 0: 1 else: 0)
  finally:
    release()

main()
