## Test runner: compiles and runs every `tests/t*.nim` in its own process, several
## at a time, so a crash or leftover state in one file cannot reach another and a
## failure names its file. Works the same on Linux and Windows (no shell tools).
##
##   nim test [names] [options]
##   nim test -- [options]    # use -- when an option immediately follows test
##   nim c -r tests/tester.nim [names] [options]
##
## Options:
##   --jobs:N          parallel files (default: half the cores)
##   --timeout:S       seconds before a file counts as hung (default 300)
##   --flags:'...'     extra compiler flags for every file (e.g. sanitizers)
##   --no-display      leave out files marked `## Needs display` (CI on Windows, servers)
##   --no-timing       leave out files marked `## Runs alone` (timing-sensitive)
##   --only-timing     run only those
##   --once            no second try for a failing file
##   --compile-only    compile the selected files without running them
##
## A file's first comment lines can say:
##   ## Needs display: <why>     a window or GL context; under Xvfb when it exists
##   ## Runs alone: <why>        measures time: run after the others, one at a time
##   ## Not on Windows: <why>    POSIX-only (sockets, signals, modes): skipped on Windows
## A failing file is run once more; if it then passes it is reported FLAKY (a bug
## to chase, not noise). Prints "N of M passed, K FAILED, F flaky" and exits 1 on
## any failure, 2 when the arguments match no test (a run that tested nothing is a
## failure).
## Each invocation gets its own build, log, and temporary directories. Test builds
## inherit the runner's build mode and C compiler before applying `--flags`.

import std/[algorithm, os, osproc, parseopt, strtabs, strutils, tempfiles, times]
when defined(windows):
  import std/streams
else:
  import std/posix

type
  Test = object
    name, file, log: string
    display, alone, notWindows: bool
  Running = object
    idx: int
    p: Process
    started: float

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

proc header(f: string): tuple[display, alone, notWindows: bool] =
  for line in lines(f):
    if not line.startsWith("##"):
      break
    let l = line.toLowerAscii
    if l.startsWith("## needs display"): result.display = true
    if l.startsWith("## runs alone"): result.alone = true
    if l.startsWith("## not on windows"): result.notWindows = true

proc execMode() =
  ## tester --exec <log> <exe> [args]: run exe, its output (stdout and stderr) to log, and exit
  ## with its exit code. On POSIX it first leads a new process group, so a timeout can kill
  ## the whole tree (xvfb-run, Xvfb, the test).
  when not defined(windows):
    discard setsid()
  let log = paramStr(2)
  var args: seq[string]
  for i in 4 .. paramCount(): args.add paramStr(i)
  let f = open(log, fmWrite)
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
  if paramCount() >= 3 and paramStr(1) == "--exec":
    execMode()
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
  var tests: seq[Test]
  var knownNames: seq[string]
  for f in walkFiles(dir / "t*.nim"):
    let n = f.extractFilename.changeFileExt("")
    if n == "tester":
      continue
    knownNames.add n
    if names.len > 0 and n notin names:
      continue
    let h = header(f)
    if (defined(windows) and h.notWindows) or (noDisplay and h.display) or
        (noTiming and h.alone) or (onlyTiming and not h.alone):
      continue
    tests.add Test(name: n, file: f, display: h.display, alone: h.alone, notWindows: h.notWindows)
  tests.sort(proc(a, b: Test): int = cmp(a.name, b.name))
  for n in names:
    if n notin knownNames:
      quit "tester: no test named " & n, 2
  if tests.len == 0:
    quit "tester: no tests to run (check the names and filters)", 2

  createDir(cacheRoot)
  let cache = createTempDir("run-", "", cacheRoot)
  let build = cache / "build"
  for t in tests.mitems:
    t.log = cache / t.name & ".log"

  proc wrapped(t: Test; log, exe: string; args: seq[string]): Process =
    # This program again, in --exec mode: it runs exe and saves its output to log, so this
    # loop holds no pipes and never blocks on a test's output.
    let env = newStringTable(modeCaseSensitive)
    for k, v in envPairs():
      if k != "WAYLAND_DISPLAY": env[k] = v
    # VBA declaration generation uses a temporary file during compilation.
    let temp = cache / "tmp" / t.name
    createDir(temp)
    for key in ["TMPDIR", "TEMP", "TMP"]:
      env[key] = temp
    startProcess(getAppFilename(), args = @["--exec", log, exe] & args, env = env,
      options = {poParentStreams})

  proc binary(t: Test): string = build / t.name / t.name.addFileExt(ExeExt)

  proc compile(t: Test): Process =
    var args = @["c", "--hints:off", "--warnings:off", "--nimcache:" & build / t.name,
      "-o:" & t.binary, "--cc:" & cCompiler]
    when defined(danger):
      args.add "-d:danger"
    elif defined(release):
      args.add "-d:release"
    for f in flags.splitWhitespace: args.add f
    args.add t.file
    wrapped(t, cache / t.name & ".compile.log", nim, args)

  proc run(t: Test): Process =
    if t.display and xvfb.len > 0:
      # Its own virtual display; no WAYLAND_DISPLAY, so no window reaches a desktop.
      wrapped(t, t.log, xvfb, @["-a", "-s", "-screen 0 1920x1080x24", t.binary])
    else:
      wrapped(t, t.log, t.binary, @[])

  proc killTree(p: Process) =
    when defined(windows):
      discard execCmd("taskkill /T /F /PID " & $p.processID & " >NUL 2>&1")
    else:
      if posix.kill(-p.processID.Pid, SIGKILL) != 0: # --exec mode leads its own group
        p.kill
    discard p.waitForExit

  # Runs `step` for each index, `parallel` at a time; `limit` seconds each (0: none).
  proc runAll(idxs: seq[int]; parallel: int; step: proc(t: Test): Process;
      limit: int): seq[int] =
    result = newSeq[int](tests.len)
    var queue = idxs
    var running: seq[Running]
    while queue.len > 0 or running.len > 0:
      while queue.len > 0 and running.len < parallel:
        let i = queue[0]
        queue.delete(0)
        running.add Running(idx: i, p: step(tests[i]), started: epochTime())
      var k = 0
      while k < running.len:
        let r = running[k]
        if not r.p.running:
          result[r.idx] = r.p.peekExitCode
          r.p.close
          running.delete(k)
          continue
        if limit > 0 and epochTime() - r.started > limit.float:
          r.p.killTree
          r.p.close
          result[r.idx] = 124
          let f = open(tests[r.idx].log, fmAppend)
          f.write "\n(timed out after " & $limit & "s)\n"
          f.close
          running.delete(k)
          continue
        inc k
      sleep(50)

  # Compile everything first (the timeout is for running, not compiling); a file that does
  # not compile fails with the compiler's output as its log.
  proc test(idxs: seq[int]; parallel: int): seq[int] =
    result = runAll(idxs, parallel, compile, 0)
    var ok: seq[int]
    for i in idxs:
      if result[i] == 0: ok.add i
      else: copyFile(cache / tests[i].name & ".compile.log", tests[i].log)
    if compileOnly:
      return
    let ran = runAll(ok, parallel, run, timeout)
    for i in ok: result[i] = ran[i]

  # Display tests share one desktop when there is no Xvfb: they run one at a time.
  var normal, serial: seq[int]
  for i, t in tests:
    if t.alone or (t.display and xvfb.len == 0): serial.add i else: normal.add i
  let t0 = epochTime()
  var codes = test(normal, jobs)
  let serialCodes = test(serial, 1)
  for i in serial: codes[i] = serialCodes[i]

  var failed, flaky: seq[int]
  for i, c in codes:
    if c != 0: failed.add i
  if failed.len > 0 and not once and not compileOnly:
    let again = test(failed, 1)
    var still: seq[int]
    for i in failed:
      if again[i] == 0: flaky.add i else: still.add i
    failed = still

  for i, t in tests:
    if i in failed:
      let why = if codes[i] == 124: "timed out after " & $timeout & "s" else: "exit " & $codes[i]
      echo "FAIL   ", t.name, " (", why, ", log ", t.log, ")"
      let lines = readFile(t.log).strip.splitLines
      for l in lines[max(0, lines.len - 20) .. ^1]:
        echo "       ", l
    elif i in flaky:
      echo "FLAKY  ", t.name, " (failed, then passed; log ", t.log, ")"
    else:
      echo (if compileOnly: "BUILT  " else: "PASS   "), t.name
  removeDir(build)
  removeDir(cache / "tmp")
  if compileOnly:
    echo tests.len - failed.len, " of ", tests.len, " compiled, ", failed.len, " FAILED (",
      formatFloat(epochTime() - t0, ffDecimal, 1), "s; nothing was run)"
    quit(if failed.len > 0: 1 else: 0)
  echo tests.len - failed.len - flaky.len, " of ", tests.len, " passed, ", failed.len,
    " FAILED, ", flaky.len, " flaky (", formatFloat(epochTime() - t0, ffDecimal, 1), "s)"
  quit(if failed.len + flaky.len > 0: 1 else: 0)

main()
