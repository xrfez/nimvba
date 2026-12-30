## Guard test for tests/tester.nim, run on a copy beside throwaway test files: a quoted
## --flags value with a space stays one compiler argument; a file that fails and then passes
## keeps the failing run's output; compilations and runs get separate temporary directories
## across files, retries, and invocations, and the tester removes them.
## Restoring whitespace splitting, overwriting the first failure log, reusing a test's
## temporary directory on retry, or leaving temporary directories behind breaks these probes.
## Dropping the retry's exit code or either failure diagnostic breaks the failed-retry probe.
## Inheriting the compiler's TMPDIR breaks the compile isolation probe.
## Classifying outcomes by exit code alone reports the exit-124 probe as a timeout.
## Clearing the timeout marker reports the sleeping probe as an ordinary exit.
## On Linux, SIGTERM to the runner while a native test sleeps ends the runner with 143 and
## leaves neither the test nor its `--exec` wrapper running; returning from the run loop on
## a stop without killing the running children leaves both.
## Without the Linux parent-death signal, SIGKILL to the runner alone leaves the sleeping
## native test and its wrapper running.
## A wrapper whose parent-death handler does not SIGKILL its own process group (or a
## wrapper armed with SIGKILL, which no handler sees) leaves a `## Needs display` test and
## the server its xvfb-run started running after SIGKILL to the runner alone; a stub
## xvfb-run stands in, because `xvfb-run -a` would take display :99.
## Using C exit in the wrapper's SIGTERM handler runs an atexit callback when the
## group kill fails. The callback changes the exit status to 97.
## Raising a failed prctl in the wrapper, or before the step log exists, printed a traceback
## instead of a named FAIL with the reason in the step's log.
## Letting the exec child's failed prctl escape also printed a traceback.
## Signalling only the outer Nim left the runner, wrapper, sleeper and private directories
## behind. Reaping Nim first misses the zombie case. Dropping the start time check accepts
## a reused PID, treating a missing stat file as live accepts a nonexistent PID, and
## leaving the private marker set exposes it to compilers and tests.
## A group SIGTERM to `nim test`, which is what `timeout` sends, left
## `$TMPDIR/nimvba-tester-*` behind: the waiting shell died before removing it.
## Dropping the shell's TERM/INT/HUP trap leaves that directory.
## Assigning the shell variable `dir` overwrote an inherited exported `dir`, so a fixture
## printing getEnv("dir") saw the private runner path instead of the caller's value.
## Assigning `nimvba_tester_dir` without unsetting it kept a caller export, so the fixture
## saw that name set instead of absent.
## A removal that accepts an empty path is not the quoted `${nimvba_tester_dir:?}` form.
## Dropping `:?` runs the stub `rm` or the shell exits 0. Matching the diagnostic fails
## when /bin/sh is bash ("parameter null or not set", not "parameter not set or null").
## Stopping only Nim did not check the runner's status, so a watch that exited 0 or 1
## still passed. The shell exits with the runner's status; that status must be 143.
## On Linux, a runner whose kill of a timed-out run does nothing (-d:testerSkipKills=1) still
## ends the `--exec` wrapper by its fallback, and one whose fallback does nothing too (2) ends
## within its bounded waits and reports the run as "could not be stopped": an unbounded wait
## after the kill keeps the runner, dropping the fallback reports the first as unstoppable.
## Removing the exec child's dieWithParent call leaves the sleeper alive after the fallback.
## Removing the getppid recheck lets both wrapper modes and --exec-child launch with a stale PID.
## On Linux, a timed-out test that starts a child which starts a grandchild leaves none of
## that tree: each level appends its pid before starting the next, and every pid in that
## list is dead after the run. Replacing killTree's group kill with a kill of the test
## process alone leaves the grandchild running. Recording pids only after the grandchild
## starts leaves the test and child untracked when the limit fires first.
## The limit line is printed and flushed before the kill attempts (printing it after them,
## or not flushing, fails); with CI set each step prints a start line, without it none does.
## Unchecked parseInt, clamping zero jobs, accepting open quotes or forwarding run
## switches lets bad options reach test selection or print a traceback.
## Accepting a bundled short switch that begins with -r (Nim reads -rd:x as -r -d:x
## and runs) lets that switch reach test selection. Accepting a run letter later in
## the bundle (Nim reads -fr as -f -r and runs; -dr is -d then -r, and Nim 2.4.2
## errors on the missing -d argument rather than defining r) does the same.
## Reporting -j as --j, or dropping "--timeout:0 turns the limit off" from the usage
## line or docs/architecture.md fails these probes. Saw fail with the architecture wording changed.
## Leaving NIM_TEST_FLAGS inherited or moving required flags before caller flags fails tflags.
## Leaving NIM_TEST_TIMEOUT inherited fails tflags with the wrong runtime timeout. The
## probe checks the default, an explicit limit and zero without waiting for a timeout.
## Hard-coding GCC breaks tflags under Clang. Omitting cleanup leaks the probe's flags.
## Removing the memory check from the start loop (or reading no NIM_DEV_MIN_GB) lets the
## two memory probes overlap with a number no machine has; removing `running.len == 0`
## from it starts nothing there, and the run is ended as hung. Removing the whole-number
## check of NIM_DEV_MIN_GB lets `many`, an empty value or -1 reach test selection.
## Runs alone: the exit-124 probe must start and finish before the test timeout.

import std/[assertions, os, osproc, sequtils, strtabs, strutils, tempfiles]
import runnerenv
when defined(linux):
  import std/[monotimes, posix, streams, times]

  proc alive(pid: int): bool =
    ## A zombie has ended; it only waits for its parent.
    try:
      result = readFile("/proc/" & $pid & "/stat").rsplit(')', 1)[1].strip[0] != 'Z'
    except IOError, OSError:
      result = false

  proc prctl(option: cint): cint {.importc: "prctl", header: "<sys/prctl.h>", varargs.}
  const prSetChildSubreaper = 36

proc main() =
  let testDir = currentSourcePath().parentDir
  let fx = createTempDir("nimvba-ttester-", "")
  defer:
    removeDir(fx)
  let tests = fx / "tests"
  let spaced = fx / "dir with space"
  let state = fx / "state"
  for d in [tests, spaced, state]:
    createDir(d)
  copyFile(testDir / "tester.nim", tests / "tester.nim")
  writeFile(spaced / "spacemod.nim", "proc spaced*(): int = 7\n")
  writeFile(
    tests / "tquoted.nim",
    """
import spacemod
const label {.strdefine.} = ""
static:
  doAssert label == "C:\\dir with \"spaces\"", "quoted definition changed: " & label
doAssert spaced() == 7
""",
  )
  # Each records its temporary directory; it must be empty, and is left with a file in it.
  writeFile(
    tests / "probe.nim",
    """
import std/[os, sequtils]
const compileTmp = getEnv("TMPDIR")
static:
  doAssert compileTmp.len > 0 and getEnv("TMP") == compileTmp and
    getEnv("TEMP") == compileTmp, "compiler temp variables differ"
  let marker = compileTmp / "compile-probe"
  doAssert not fileExists(marker), "compiler temporary directory was shared: " & compileTmp
  writeFile(marker, "")
let t = getTempDir()
let assignedTmp = getEnv("TMPDIR")
doAssert getEnv("TMP") == assignedTmp and getEnv("TEMP") == assignedTmp and
  normalizedPath(t) == normalizedPath(assignedTmp),
  "run temp variables differ"
doAssert toSeq(walkDir(t)).len == 0, "temporary directory not empty: " & t
writeFile(t / "probe", "x")
let f = open(getEnv("FX_STATE") / "dirs", fmAppend)
f.writeLine compileTmp
f.writeLine t
f.close
""",
  )
  for n in ["ta", "tb"]:
    writeFile(tests / n & ".nim", "include probe\n")
  writeFile(
    tests / "tflaky.nim",
    """
include probe
let mark = getEnv("FX_STATE") / "flaky.mark"
if not fileExists(mark):
  writeFile(mark, "")
  echo "FIRST-RUN-DIAGNOSTIC"
  quit 3
when defined(failAgain):
  echo "RETRY-DIAGNOSTIC"
  quit 4
echo "retry passed"
""",
  )

  let runner = fx / "tester".addFileExt(ExeExt)
  proc invoke(exe: string, args: seq[string], env = plainEnv()): (string, int) =
    let child = startProcess(
      exe, workingDir = fx, args = args, env = env, options = {poStdErrToStdOut}
    )
    defer:
      child.close()
    let (lines, code) = child.readLines()
    result = (lines.join("\n"), code)

  let (build, buildCode) = invoke(
    getCurrentCompilerExe(),
    @[
      "c",
      "--skipParentCfg:on",
      "--skipUserCfg:on",
      "--hints:off",
      "--warnings:off",
      "--nimcache:" & fx / "runner-cache",
      "-o:" & runner,
      tests / "tester.nim",
    ],
  )
  doAssert buildCode == 0, build
  putEnv("FX_STATE", state)
  putEnv("XDG_CACHE_HOME", fx / "cache")
  let cache = fx / "cache" / "nim" / "nimvba-tests"
  let quotedFlags = " \t--path:\"" & spaced & "\"  -d:label='C:\\dir with \"spaces\"'"

  const keys = ["NIM_TEST_FLAGS", "FX_FLAGS", "NIM_TEST_TIMEOUT", "FX_TIMEOUT"]
  let saved = plainEnv()
  block nestedBuildFlags:
    defer:
      for key in keys:
        if saved.hasKey(key):
          putEnv(key, saved[key])
        else:
          delEnv(key)
    let probe = tests / "tflags.nim"
    defer:
      removeFile(probe)
    writeFile(
      probe,
      """
import std/os
const compiled = getEnv("NIM_TEST_FLAGS")
const compiler = when defined(clang): "--cc:clang" else: "--cc:gcc"
let expected = compiler & getEnv("FX_FLAGS")
doAssert getEnv("NIM_TEST_FLAGS") == expected, "wrong runtime NIM_TEST_FLAGS"
doAssert compiled == expected, "wrong compile-time NIM_TEST_FLAGS"
doAssert getEnv("NIM_TEST_TIMEOUT") == getEnv("FX_TIMEOUT"), "wrong runtime NIM_TEST_TIMEOUT"
""",
    )
    putEnv("NIM_TEST_FLAGS", "-d:stale")
    putEnv("FX_FLAGS", "")
    putEnv("NIM_TEST_TIMEOUT", "123")
    putEnv("FX_TIMEOUT", "900")
    let (plain, plainCode) = invoke(runner, @["tflags", "--once"])
    doAssert plainCode == 0 and "PASS   tflags" in plain, plain

    let releaseRunner = fx / "releaseTester".addFileExt(ExeExt)
    let (built, code) = invoke(
      getCurrentCompilerExe(),
      @[
        "c",
        "--skipParentCfg:on",
        "--skipUserCfg:on",
        "--hints:off",
        "--warnings:off",
        "--nimcache:" & fx / "release-cache",
        "-d:release",
        "-d:testerRequiredFlags=-d:required",
        "-o:" & releaseRunner,
        tests / "tester.nim",
      ],
    )
    doAssert code == 0, built
    putEnv(
      "FX_FLAGS",
      " " &
        quoteShellCommand(
          ["-d:release", "--path:" & spaced, "-d:caller", "-d:required"]
        ),
    )
    for seconds in ["60", "0"]:
      putEnv("FX_TIMEOUT", seconds)
      let (output, runCode) = invoke(
        releaseRunner,
        @[
          "tflags",
          "--once",
          "--flags:--path:\"" & spaced & "\" -d:caller",
          "--timeout:" & seconds,
        ],
      )
      doAssert runCode == 0 and "PASS   tflags" in output, output

  for key in keys:
    doAssert existsEnv(key) == saved.hasKey(key) and
      getEnv(key) == saved.getOrDefault(key), "leaked " & key

  block argumentErrors:
    var errors: seq[string] = @[]
    for (arg, message) in [
      ("--jobs:many", "--jobs needs a whole number, not 'many'"),
      ("--jobs:bad\nvalue", "--jobs needs a whole number, not 'bad\\nvalue'"),
      ("--jobs:0", "--jobs needs 1 or more, not 0"),
      ("-j:0", "-j needs 1 or more, not 0"),
      ("-j:-1", "-j needs 1 or more, not -1"),
      ("--timeout:", "--timeout needs a whole number, not ''"),
      ("--timeout:1.5", "--timeout needs a whole number, not '1.5'"),
      (
        "--timeout:999999999999999999999",
        "--timeout needs a whole number, not '999999999999999999999'",
      ),
      ("--timeout:-1", "--timeout needs 0 or more, not -1"),
      (
        "--flags:-rd:x",
        "--flags must not contain -rd:x: the tester runs the tests itself",
      ),
      (
        "--flags:-Rd:x",
        "--flags must not contain -Rd:x: the tester runs the tests itself",
      ),
      ("--flags:-fr", "--flags must not contain -fr: the tester runs the tests itself"),
      ("--flags:-dr", "--flags must not contain -dr: the tester runs the tests itself"),
      ("--flags:-r", "--flags must not contain -r: the tester runs the tests itself"),
      (
        "--flags:--run",
        "--flags must not contain --run: the tester runs the tests itself",
      ),
      (
        "--flags:-d:x --run:on",
        "--flags must not contain --run:on: the tester runs the tests itself",
      ),
      (
        "--flags:'--R=on'",
        "--flags must not contain --R=on: the tester runs the tests itself",
      ),
      (
        "--flags:--r_uN",
        "--flags must not contain --r_uN: the tester runs the tests itself",
      ),
      (
        "--flags:--path:'missing quote",
        "--flags has an unterminated quote: --path:'missing quote",
      ),
    ]:
      # Argument errors must precede even the unknown test diagnostic.
      let (output, code) = invoke(runner, @["tmissing", "--compile-only", arg])
      if code != 2 or output != "tester: " & message:
        errors.add arg & " expected one argument error (exit " & $code & "): " & output
    doAssert errors.len == 0, errors.join("\n")
    for arg in ["--flags:-d:r", "--flags:--hints:-r"]:
      let (output, code) = invoke(runner, @["tmissing", "--compile-only", arg])
      doAssert code == 2 and output == "tester: no test named tmissing",
        arg & " was refused or did not reach selection: " & output

  block memoryValue:
    var env = plainEnv()
    for (value, message) in [
      ("many", "needs a whole number, not 'many'"),
      ("", "needs a whole number, not ''"),
      ("1.5", "needs a whole number, not '1.5'"),
      ("-1", "needs 0 or more, not -1"),
    ]:
      env["NIM_DEV_MIN_GB"] = value
      let (output, code) = invoke(runner, @["tmissing", "--compile-only"], env)
      doAssert code == 2 and output == "tester: NIM_DEV_MIN_GB " & message,
        "'" & value & "' was not refused (exit " & $code & "): " & output

  when defined(linux):
    block shortMemory:
      # Record entry before compiler work so a compile-only overlap cannot hide
      # behind different compiler startup times. The built scripts do the same on run.
      let
        script = fx / "meet.sh"
        compiler = fx / "fake-nim"
        memoryRunner = fx / "memory-tester"
      writeFile(
        script,
        """
#!/bin/sh
set -eu
printf 'in\n' >> "$1"
tries=$FX_TRIES
while [ "$(grep -c '^in$' "$1")" -lt 2 ] && [ "$tries" -gt 0 ]; do
  sleep 0.1
  tries=$((tries - 1))
done
printf 'out\n' >> "$1"
""",
      )
      writeFile(
        compiler,
        """
#!/bin/sh
set -eu
"$FX_MEET" "$FX_STATE/compiles"
for arg do
  case "$arg" in
    -o:*) out=${arg#-o:}; break ;;
  esac
done
mkdir -p "${out%/*}"
cat > "$out" <<'RUN'
#!/bin/sh
exec "$FX_MEET" "$FX_STATE/runs"
RUN
chmod +x "$out"
""",
      )
      for file in [script, compiler]:
        setFilePermissions(file, {fpUserRead, fpUserWrite, fpUserExec})
      let (built, buildStatus) = invoke(
        getCurrentCompilerExe(),
        @[
          "c",
          "--skipParentCfg:on",
          "--skipUserCfg:on",
          "--hints:off",
          "--warnings:off",
          "--nimcache:" & fx / "runner-cache",
          "-d:testerNim=" & compiler,
          "-o:" & memoryRunner,
          tests / "tester.nim",
        ],
      )
      doAssert buildStatus == 0, built

      let probes = [tests / "tmeeta.nim", tests / "tmeetb.nim"]
      defer:
        for probe in probes:
          removeFile(probe)
      for probe in probes:
        writeFile(probe, "discard\n")

      var hasMemAvailable = false
      try:
        for line in lines("/proc/meminfo"):
          if line.startsWith("MemAvailable:"):
            let fields = line.splitWhitespace
            if fields.len > 1:
              discard parseInt(fields[1])
              hasMemAvailable = true
            break
      except IOError, ValueError:
        discard

      for least in [$high(int), "0"]:
        let serial = hasMemAvailable and least != "0"
        let expected = if serial: "in\nout\nin\nout\n" else: "in\nin\nout\nout\n"
        var env = plainEnv()
        env["NIM_DEV_MIN_GB"] = least
        # Only the first process in a serialized pair has to wait out the meeting.
        env["FX_TRIES"] = if serial: "20" else: "600"
        env["FX_MEET"] = script
        for step in ["compiles", "runs"]:
          removeFile(state / step)
        let child = startProcess(
          memoryRunner,
          workingDir = fx,
          args = ["tmeeta", "tmeetb", "--jobs:2", "--once"],
          env = env,
          options = {poStdErrToStdOut},
        )
        defer:
          child.close()
        let code = child.waitForExit(180_000)
        # waitForExit kills a runner that is still running when its time is up.
        doAssert code != 128 + SIGKILL, "runner hung with NIM_DEV_MIN_GB=" & least
        let output = child.outputStream.readAll
        doAssert code == 0 and "2 of 2 passed" in output, output
        for step in ["compiles", "runs"]:
          let got = readFile(state / step)
          doAssert got == expected,
            step & " with NIM_DEV_MIN_GB=" & least & " recorded:\n" & got

  block timeoutZeroOff:
    let root = testDir.parentDir
    for (name, path) in [
      ("usage", testDir / "tester.nim"),
      ("architecture", root / "docs" / "architecture.md"),
    ]:
      let content = readFile(path).replace("`", "")
      doAssert "--timeout:0 turns the limit off" in content,
        name & " does not say --timeout:0 turns the limit off"
      doAssert "default 900" in content, name & " does not say default 900"

  block timeoutAndExit:
    let exitProbe = tests / "t124.nim"
    let timeoutProbe = tests / "tslow.nim"
    writeFile(exitProbe, "quit 124\n")
    writeFile(timeoutProbe, "import std/os\nsleep 10_000\n")
    defer:
      removeFile(exitProbe)
      removeFile(timeoutProbe)
    let (output, code) =
      invoke(runner, @["t124", "tslow", "--jobs:2", "--once", "--timeout:2"])
    doAssert code == 1 and "0 of 2 passed, 2 FAILED, 0 flaky" in output, output
    doAssert "FAIL   t124 (exit 124," in output,
      "exit 124 was reported as a timeout:\n" & output
    doAssert "FAIL   tslow (timed out after 2s," in output,
      "sleeping test was not reported as timed out:\n" & output

  block quotedFlagsAndFlakyRetry:
    let (out1, code1) = invoke(runner, @["--jobs:1", "--flags:" & quotedFlags])
    doAssert "PASS   tquoted" in out1, out1
    doAssert code1 == 1 and "FLAKY  tflaky (first run exit 3" in out1, out1
    doAssert "FIRST-RUN-DIAGNOSTIC" in out1,
      "the failing run's output is not shown:\n" & out1
    let firstRun =
      toSeq(walkDirs(cache / "run-*")).filterIt(fileExists(it / "tflaky.fail.log"))[0]
    doAssert "FIRST-RUN-DIAGNOSTIC" in readFile(firstRun / "tflaky.fail.log")
    doAssert "retry passed" in readFile(firstRun / "tflaky.log")

    let (out2, code2) = invoke(runner, @["ta", "tflaky", "--jobs:1"])
    doAssert code2 == 0 and "2 of 2 passed" in out2, out2
    let otherRuns = toSeq(walkDirs(cache / "run-*")).filterIt(
        it != firstRun and fileExists(it / "ta.log")
      )
    doAssert otherRuns.len == 1, $otherRuns
    doAssert not fileExists(otherRuns[0] / "tflaky.fail.log"),
      "a stale failure log was used"
    doAssert fileExists(firstRun / "tflaky.fail.log"),
      "the earlier invocation lost its log"
    let dirs = readFile(state / "dirs").strip.splitLines
    # A compile and a run for ta, tb, two tflaky attempts, then ta and tflaky again.
    doAssert dirs.len == 12, $dirs
    doAssert dirs.deduplicate.len == dirs.len,
      "a temporary directory was shared: " & $dirs
    for d in dirs:
      doAssert not dirExists(d), "temporary directory left behind: " & d

  block failedRetry:
    removeFile(state / "flaky.mark")
    let (output, code) = invoke(runner, @["tflaky", "--flags:-d:failAgain"])
    doAssert code == 1 and "FAIL   tflaky (exit 4" in output, output
    doAssert "first run: exit 3" in output and ".fail.log" in output, output
    doAssert "FIRST-RUN-DIAGNOSTIC" in output and "RETRY-DIAGNOSTIC" in output, output

  block quotedFlagsThroughNimTest:
    copyFile(testDir.parentDir / "config.nims", fx / "config.nims")
    createDir(fx / "tools") # config.nims imports it
    copyFile(
      testDir.parentDir / "tools" / "zigcommand.nim", fx / "tools" / "zigcommand.nim"
    )
    let (output, code) = invoke(
      getCurrentCompilerExe(),
      @[
        "--skipParentCfg:on",
        "test",
        "tquoted",
        "--compile-only",
        "--flags:" & quotedFlags,
      ],
    )
    doAssert code == 0 and "1 of 1 compiled, 0 FAILED" in output, output

  when defined(linux):
    block inheritedShellDir:
      copyFile(testDir.parentDir / "config.nims", fx / "config.nims")
      createDir(fx / "tools")
      copyFile(
        testDir.parentDir / "tools" / "zigcommand.nim", fx / "tools" / "zigcommand.nim"
      )
      let probe = tests / "tinheriteddir.nim"
      writeFile(
        probe,
        "import std/os\n" & "echo getEnv(\"dir\")\n" &
          "if existsEnv(\"nimvba_tester_dir\"): echo getEnv(\"nimvba_tester_dir\")\n" &
          "else: echo \"absent\"\n",
      )
      defer:
        removeFile(probe)
      proc runTask(task: string) =
        let home = fx / ("direnv-" & task)
        createDir(home)
        let env = plainEnv()
        env["dir"] = "caller"
        env["nimvba_tester_dir"] = "caller-export"
        env["XDG_CACHE_HOME"] = home
        let child = startProcess(
          getCurrentCompilerExe(),
          workingDir = fx,
          env = env,
          args = ["--skipParentCfg:on", task, "tinheriteddir", "--once"],
          options = {poStdErrToStdOut},
        )
        let (lines, code) = child.readLines()
        child.close()
        let output = lines.join("\n")
        doAssert code == 0, task & " failed:\n" & output
        var logs: seq[string] = @[]
        for path in walkDirRec(home):
          if path.endsWith("/tinheriteddir.log"):
            logs.add path
        doAssert logs.len == 1,
          task & ": expected one log, got " & $logs & "\n" & output
        let printed = readFile(logs[0]).strip.splitLines
        doAssert printed == @["caller", "absent"],
          task & ": fixture printed " & printed.join(" | ")

      runTask("test")
      if findExe("clang").len > 0:
        runTask("asan")

    block emptyRemovalRefused:
      let wrapper = readFile(testDir.parentDir / "config.nims")
      const removal = "\\\"${nimvba_tester_dir:?}\\\""
      doAssert removal in wrapper,
        "private runner removal is not a quoted empty refusal"
      let stubDir = fx / "rm-stub"
      createDir(stubDir)
      let called = state / "rm-called"
      writeFile(stubDir / "rm", "#!/bin/sh\necho called > " & quoteShell(called) & "\n")
      inclFilePermissions(stubDir / "rm", {fpUserExec})
      let shell =
        "PATH=" & quoteShell(stubDir) & ":$PATH; nimvba_tester_dir=; rm -r -- \"" &
        "${nimvba_tester_dir:?}" & "\""
      var shells = @["/bin/sh"]
      let bash = findExe("bash")
      if bash.len > 0:
        let asSh = fx / "bash-as-sh" / "sh"
        createDir(asSh.parentDir)
        createSymlink(bash, asSh)
        shells.add asSh
      for sh in shells:
        if fileExists(called):
          removeFile(called)
        let (refused, refusedCode) =
          execCmdEx(quoteShell(sh) & " -c " & quoteShell(shell))
        doAssert refusedCode != 0 and not fileExists(called),
          sh & ": exit " & $refusedCode & ", rm called " & $fileExists(called) & "\n" &
            refused

    block stoppedOuterNim:
      let sleeper = tests / "touter.nim"
      let ready = state / "outer.pids"
      writeFile(
        sleeper,
        """
import std/[os, posix]
const inherited = existsEnv("NIMVBA_TEST_OWNER")
let state = getEnv("FX_STATE")
writeFile(state / "outer.tmp", $getCurrentProcessId() & " " & $getppid() & " " &
  $(inherited or existsEnv("NIMVBA_TEST_OWNER")))
moveFile(state / "outer.tmp", state / "outer.pids")
sleep 120_000
""",
      )
      defer:
        removeFile(sleeper)
      # After Nim dies, its shell is reparented here, so the shell's exit status is visible.
      doAssert prctl(prSetChildSubreaper, 1.culong) == 0
      defer:
        discard prctl(prSetChildSubreaper, 0.culong)

      proc stopOuter(task: string, sig: cint, group = false) =
        let label = task & " signal " & $sig & (if group: " group" else: "")
        let home = fx / label
        createDir(home)
        let env = plainEnv()
        env["TMPDIR"] = home
        env["XDG_CACHE_HOME"] = home
        removeFile(ready)
        # A group signal must not include this test. setsid execs Nim as the session leader.
        let outer =
          if group:
            startProcess(
              findExe("setsid"),
              workingDir = fx,
              env = env,
              args = [
                "-w",
                getCurrentCompilerExe(),
                "--skipParentCfg:on",
                task,
                "touter",
                "--once",
              ],
              options = {poParentStreams},
            )
          else:
            startProcess(
              getCurrentCompilerExe(),
              workingDir = fx,
              env = env,
              args = ["--skipParentCfg:on", task, "touter", "--once"],
              options = {poParentStreams},
            )
        var tree: seq[int] = @[]
        var shellPid = 0
        defer:
          if outer.running:
            outer.kill()
          discard outer.waitForExit()
          outer.close()
          if shellPid > 0:
            if alive(shellPid):
              discard posix.kill(shellPid.Pid, SIGKILL)
            var st: cint
            discard waitpid(shellPid.Pid, st, 0)
          for pid in tree:
            if alive(pid):
              discard posix.kill(pid.Pid, SIGKILL)
        for _ in 1 .. 1200:
          if fileExists(ready) or not outer.running:
            break
          sleep(50)
        doAssert fileExists(ready) and outer.running, label & ": sleeper did not start"
        let info = readFile(ready).splitWhitespace()
        let wrapper = parseInt(info[1])
        let parent =
          readFile("/proc/" & $wrapper & "/stat").rsplit(')', 1)[1].splitWhitespace()[1]
        tree = @[parseInt(info[0]), wrapper, parseInt(parent)]
        # The shell is the runner's parent and exits with the runner's status.
        shellPid = parseInt(
          readFile("/proc/" & parent & "/stat").rsplit(')', 1)[1].splitWhitespace()[1]
        )
        let run = toSeq(walkDirs(home / "nim" / "nimvba-tests" / "run-*"))[0]
        let privateDir = toSeq(walkDirs(home / "nimvba-tester-*"))[0]
        let dirs = @[run / "build", run / "tmp", privateDir]
        doAssert tree.allIt(alive(it)) and dirs.allIt(dirExists(it)), label
        # system(3) can ignore INT while Nim waits for its shell. Only an actual
        # exit is observable. In that case verify the run stays up, then end Nim.
        var ignoresInt = false
        for line in lines("/proc/" & $outer.processID & "/status"):
          if line.startsWith("SigIgn:"):
            ignoresInt = (parseHexInt(line.splitWhitespace()[1]) and 2) != 0
        if group:
          let pgrp = parseInt(
            readFile("/proc/" & $outer.processID & "/stat").rsplit(')', 1)[1].splitWhitespace()[
              2
            ]
          )
          doAssert pgrp == outer.processID, label & ": not its own process group"
          doAssert posix.kill(-outer.processID.Pid, sig) == 0
        else:
          doAssert posix.kill(outer.processID.Pid, sig) == 0
        if not group and sig == SIGINT and ignoresInt:
          doAssert outer.running and tree.allIt(alive(it)),
            "ignored INT stopped the run"
          doAssert posix.kill(outer.processID.Pid, SIGTERM) == 0
        # Leave HUP's zombie in /proc until the runner has noticed it.
        for _ in 1 .. 100:
          if sig != SIGHUP:
            discard outer.running
          if not alive(outer.processID) and not tree.anyIt(alive(it)) and
              not dirs.anyIt(dirExists(it)):
            break
          sleep(50)
        doAssert not alive(outer.processID), label & ": Nim did not exit"
        doAssert not tree.anyIt(alive(it)),
          label & ": surviving test, wrapper or runner " & $tree.filterIt(alive(it))
        if not group:
          var shellCode = -1
          for _ in 1 .. 100:
            var st: cint
            let wr = int(waitpid(shellPid.Pid, st, WNOHANG))
            if wr == shellPid and WIFEXITED(st):
              shellCode = WEXITSTATUS(st).int
              break
            elif wr < 0:
              break
            else:
              sleep(50)
          doAssert shellCode == 143, label & ": runner status " & $shellCode
        if group:
          let left = toSeq(walkDirs(home / "nimvba-tester-*"))
          doAssert left.len == 0, label & ": nimvba-tester directory left " & $left
        doAssert not dirs.anyIt(dirExists(it)),
          label & ": directories left " & $dirs.filterIt(dirExists(it))
        doAssert info[2] == "false", label & ": private marker inherited"

      for sig in [SIGTERM, SIGINT, SIGHUP]:
        stopOuter("test", sig)
      # timeout signals the group. The private runner directory must be gone.
      stopOuter("test", SIGTERM, group = true)
      if findExe("clang").len > 0:
        stopOuter("asan", SIGTERM)

      # Stop before option parsing even if the owner died before the first poll.
      let env = plainEnv()
      for marker in [$getCurrentProcessId() & ":9999999999999999999", "0:1"]:
        env["NIMVBA_TEST_OWNER"] = marker
        let stale = startProcess(
          runner,
          workingDir = fx,
          env = env,
          args = ["--invalid"],
          options = {poParentStreams},
        )
        defer:
          stale.close()
        doAssert stale.waitForExit() == 143,
          "stale owner accepted at startup: " & marker

    proc groupMembers(pgrp: int): seq[int] =
      ## Live processes in process group pgrp.
      for kind, path in walkDir("/proc"):
        let name = path.extractFilename
        if kind == pcDir and name.allCharsInSet(Digits):
          var fields: seq[string] = @[]
          try:
            fields = readFile(path / "stat").rsplit(')', 1)[1].splitWhitespace()
          except IOError, OSError:
            fields = @[]
          if fields.len > 2 and fields[2] == $pgrp and fields[0] != "Z":
            result.add parseInt(name)

    proc stopNativeRun(sig: cint, display = false) =
      # The test records its pid and its parent's (the runner's `--exec` wrapper, or
      # xvfb-run for a `## Needs display` test), then sleeps.
      let pids = state / "sleep.pids"
      removeFile(pids)
      let sleeper = tests / "tstopsleep.nim"
      let mark = if display: "## Needs display: a fixture under xvfb-run\n" else: ""
      writeFile(
        sleeper,
        mark & "import std/[os, posix]\n" &
          "writeFile(getEnv(\"FX_STATE\") / \"sleep.pids.tmp\", " &
          "$getCurrentProcessId() & \" \" & $getppid())\n" &
          "moveFile(getEnv(\"FX_STATE\") / \"sleep.pids.tmp\", getEnv(\"FX_STATE\") / " &
          "\"sleep.pids\")\nsleep 120_000\n",
      )
      let env = plainEnv()
      let server = state / "server.pid"
      if display:
        # Stands in for xvfb-run: a shell that starts its server in the background and the
        # test (its last argument) in the foreground, in the group the wrapper leads. No X
        # server: `xvfb-run -a` would take display :99.
        let stubs = fx / "stubs"
        createDir(stubs)
        writeFile(
          stubs / "xvfb-run",
          "#!/bin/sh\nsleep 120 &\necho $! > \"$FX_STATE/" &
            "server.pid\"\nfor arg; do exe=$arg; done\n\"$exe\"\n",
        )
        setFilePermissions(stubs / "xvfb-run", {fpUserRead, fpUserWrite, fpUserExec})
        env["PATH"] = stubs & ":" & getEnv("PATH")
        removeFile(server)
      let child = startProcess(
        runner,
        workingDir = fx,
        args = ["tstopsleep", "--once", "--timeout:180"],
        env = env,
        options = {poParentStreams},
      )
      var children: seq[int] = @[]
      defer:
        if child.running:
          discard posix.kill(child.processID.Pid, SIGKILL)
          discard child.waitForExit()
        child.close()
        for pid in children:
          discard posix.kill(pid.Pid, SIGKILL)
        removeFile(sleeper)
      for _ in 1 .. 1200:
        if fileExists(pids) or not child.running:
          break
        sleep(100)
      doAssert fileExists(pids) and child.running, "the sleeping test did not start"
      children = readFile(pids).splitWhitespace.mapIt(parseInt(it))
      doAssert children.len == 2 and children.allIt(alive(it)),
        "missing test or wrapper"
      if display:
        # The wrapper leads the group of xvfb-run, its server and the test.
        let wrapper = parseInt(
          readFile("/proc/" & $children[0] & "/stat").rsplit(')', 1)[1].splitWhitespace()[
            2
          ]
        )
        children = groupMembers(wrapper)
        doAssert fileExists(server), "the stub xvfb-run started no server"
        let serverPid = parseInt(readFile(server).strip)
        doAssert wrapper != child.processID and serverPid in children and
          wrapper in children and children.len >= 4,
          "group of the display test: " & $children
      doAssert posix.kill(child.processID.Pid, sig) == 0
      if sig == SIGTERM:
        for _ in 1 .. 300:
          if not child.running:
            break
          sleep(100)
        doAssert not child.running, "runner did not exit after SIGTERM"
        let code = child.waitForExit()
        doAssert code == 143, "SIGTERM exited " & $code
      let deadline =
        getMonoTime() + initDuration(seconds = if sig == SIGKILL: 2 else: 5)
      while getMonoTime() < deadline and children.anyIt(alive(it)):
        sleep(20)
      let left = children.filterIt(alive(it))
      doAssert left.len == 0,
        "processes left after signal " & $sig & " (test, --exec): " & $left

    block killedRunnerLeavesNoStep:
      stopNativeRun(SIGKILL)

    block killedRunnerLeavesNoDisplayStep:
      stopNativeRun(SIGKILL, display = true)

    block stoppedNativeRun:
      stopNativeRun(SIGTERM)

    block groupKillFailureExitsImmediately:
      let exe = fx / "tester-kill-denied"
      let source = tests / "killdenied.nim"
      writeFile(
        source,
        """
{.passL: "-Wl,--wrap=kill".}
{.compile: "killdenied.c".}
include tester
""",
      )
      writeFile(
        tests / "killdenied.c",
        """
#include <errno.h>
#include <stdlib.h>
#include <unistd.h>

int __wrap_kill(pid_t pid, int sig) {
  errno = EPERM;
  return -1;
}

static void on_exit_probe(void) {
  _exit(97);
}

__attribute__((constructor)) static void install_exit_probe(void) {
  atexit(on_exit_probe);
}
""",
      )
      let (build, buildCode) = invoke(
        getCurrentCompilerExe(),
        @[
          "c",
          "--skipParentCfg:on",
          "--skipUserCfg:on",
          "--hints:off",
          "--warnings:off",
          "--nimcache:" & fx / "runner-cache-kill-denied",
          "-o:" & exe,
          source,
        ],
      )
      doAssert buildCode == 0, build
      let env = plainEnv()
      env["NIMVBA_TEST_PARENT"] = $getCurrentProcessId()
      for mode in ["--exec", "--exec-direct"]:
        let (output, code) = invoke(
          exe,
          @[
            mode,
            state / "kill-denied.log",
            "/bin/sh",
            "-c",
            "kill -TERM \"$PPID\" && exec sleep 5",
          ],
          env,
        )
        doAssert code == 1,
          mode & " after denied group kill exited " & $code & "\n" & output

    block unstoppableRun:
      # Runners built with -d:testerSkipKills: 1 skips the kill of the process group, 2 also
      # its fallback. tstuck records its pid and its `--exec` wrapper's, then sleeps.
      let pids = state / "stuck.pids"
      let stuck = tests / "tstuck.nim"
      writeFile(
        stuck,
        "import std/[os, posix]\n" &
          "writeFile(getEnv(\"FX_STATE\") / \"stuck.pids.tmp\", " &
          "$getCurrentProcessId() & \" \" & $getppid())\n" &
          "moveFile(getEnv(\"FX_STATE\") / \"stuck.pids.tmp\", getEnv(\"FX_STATE\") / " &
          "\"stuck.pids\")\nsleep 120_000\n",
      )
      var left: seq[int]
      defer:
        for pid in left:
          discard posix.kill(pid.Pid, SIGKILL)
        removeFile(stuck)
      for skip in [1, 2]:
        let exe = fx / "tester-skip" & $skip
        let (build, buildCode) = invoke(
          getCurrentCompilerExe(),
          @[
            "c",
            "--skipParentCfg:on",
            "--skipUserCfg:on",
            "--hints:off",
            "--warnings:off",
            "--nimcache:" & fx / "runner-cache-skip" & $skip,
            "-d:testerSkipKills=" & $skip,
            "-o:" & exe,
            tests / "tester.nim",
          ],
        )
        doAssert buildCode == 0, build
        removeFile(pids)
        let env = plainEnv()
        if skip == 2:
          env["CI"] = "true"
        # Into a file, not a pipe: a wrapper that outlives the runner would hold a pipe open.
        let outFile = fx / "stuck" & $skip & ".out"
        let child = startProcess(
          "/bin/sh",
          workingDir = fx,
          env = env,
          args = [
            "-c", "out=$1; shift; exec \"$@\" > \"$out\" 2>&1", "sh", outFile, exe,
            "tstuck", "--once", "--timeout:2",
          ],
          options = {},
        )
        var limitFirst = false
        for _ in 1 .. 900:
          if not child.running:
            break
          let seen =
            if fileExists(outFile):
              readFile(outFile)
            else:
              ""
          if not limitFirst and "LIMIT  run tstuck passed its limit of 2s" in seen:
            limitFirst = "could not be stopped" notin seen and child.running
          sleep(100)
        let ended = not child.running
        if not ended:
          discard posix.kill(child.processID.Pid, SIGKILL)
        let code = child.waitForExit()
        child.close()
        if fileExists(pids):
          left.add readFile(pids).splitWhitespace.mapIt(parseInt(it))
        let output = readFile(outFile)
        doAssert ended,
          "runner did not end: the wait after a kill has no limit\n" & output
        doAssert code == 1 and "0 of 1 passed, 1 FAILED, 0 flaky" in output, output
        doAssert "LIMIT  run tstuck passed its limit of 2s; stopping it" in output,
          output
        if skip == 1:
          doAssert "FAIL   tstuck (timed out after 2s, log" in output and
            "could not be stopped" notin output,
            "the fallback kill did not stop it:\n" & output
          doAssert left.len == 2,
            "the sleeper did not record its PID and its wrapper's PID"
          let deadline = getMonoTime() + initDuration(seconds = 2)
          while getMonoTime() < deadline and left.anyIt(alive(it)):
            sleep(20)
          let survivors = left.filterIt(alive(it))
          doAssert survivors.len == 0,
            "processes left after the fallback kill (test, --exec): " & $survivors
          doAssert "START  " notin output, "step lines without CI set:\n" & output
        else:
          doAssert "FAIL   tstuck (timed out after 2s and could not be stopped, log" in
            output, output
          doAssert "LIMIT  run tstuck could not be stopped; going on without it" in
            output, output
          doAssert "START  compile tstuck" in output and "START  run tstuck" in output,
            "no step lines with CI set:\n" & output
          doAssert limitFirst,
            "the limit line was not in the log before the kill attempts"

    block staleParentPreventsLaunch:
      let env = plainEnv()
      env["NIMVBA_TEST_PARENT"] = "0"
      var launched: seq[string] = @[]
      for mode in ["--exec", "--exec-direct", "--exec-child"]:
        let marker = state / (mode & ".started")
        let parentOrLog =
          if mode == "--exec-child":
            "0"
          else:
            state / "stale-parent.log"
        let (output, code) = invoke(
          runner,
          @[
            mode, parentOrLog, "/bin/sh", "-c", "printf started > \"$1\"; exit 1", "sh",
            marker,
          ],
          env,
        )
        doAssert code == 1,
          mode & " with a stale parent PID exited " & $code & "\n" & output
        if fileExists(marker):
          launched.add(mode)
      doAssert launched.len == 0, "steps launched with a stale parent PID: " & $launched

    block failedPrctlIsNamed:
      # Fail the wrapper's or child's request before the compile step starts Nim.
      for (fault, mode) in [
        ("testerFailPrctl", "--exec"), ("testerFailChildPrctl", "--exec-child")
      ]:
        let exe = fx / fault
        let (build, buildCode) = invoke(
          getCurrentCompilerExe(),
          @[
            "c",
            "--skipParentCfg:on",
            "--skipUserCfg:on",
            "--hints:off",
            "--warnings:off",
            "--nimcache:" & fx / (fault & "-cache"),
            "-d:" & fault,
            "-o:" & exe,
            tests / "tester.nim",
          ],
        )
        doAssert buildCode == 0, build
        let reason = "tester " & mode & ": setting the parent-death signal: "
        let (output, code) = invoke(exe, @["tquoted", "--once"])
        doAssert code == 1 and "FAIL   tquoted (exit 1, log" in output and
          reason in output and "unhandled exception" notin output, output

        let env = plainEnv()
        env["NIMVBA_TEST_PARENT"] = $getCurrentProcessId()
        let log = state / "failed-prctl.log"
        let (directOutput, directCode) =
          invoke(exe, @["--exec-direct", log, "/bin/true"], env)
        let diagnostic = readFile(log)
        doAssert directCode == 1 and diagnostic.startsWith(reason) and
          "unhandled exception" notin diagnostic, directOutput & diagnostic

        if mode == "--exec-child":
          let child = startProcess(
            exe,
            workingDir = fx,
            env = env,
            args = [mode, $getCurrentProcessId(), "/bin/true"],
            options = {},
          )
          defer:
            child.close()
          let error = child.errorStream.readAll()
          doAssert child.waitForExit() == 1 and child.outputStream.readAll() == "" and
            error.startsWith(reason) and "unhandled exception" notin error, error

    block grandchildTimeout:
      # Test starts a child which starts a grandchild, then hangs. Each level appends
      # its pid before starting the next, so a limit that fires early still names what
      # to kill. After the short timeout every recorded pid is dead. Extra descriptors
      # are closed once, so a survivor cannot hold the runner's output open.
      let pids = state / "grand.pid"
      let grand = tests / "tgrand.nim"
      writeFile(
        grand,
        """
import std/[os, osproc, posix]
proc closeExtra() =
  for fd in 3 .. 64:
    discard posix.close(fd.cint)
proc notePid(state: string) =
  let f = open(state / "grand.pid", fmAppend)
  f.write($getCurrentProcessId() & " ")
  f.close()
let state = getEnv("FX_STATE")
closeExtra()
if paramCount() == 0:
  notePid(state)
  discard startProcess(getAppFilename(), args = ["child"])
  sleep 120_000
elif paramStr(1) == "child":
  notePid(state)
  discard startProcess(getAppFilename(), args = ["grand"])
  sleep 120_000
else:
  notePid(state)
  sleep 120_000
""",
      )
      defer:
        if fileExists(grand):
          removeFile(grand)
        if fileExists(pids):
          for word in readFile(pids).splitWhitespace:
            let pid = parseInt(word)
            if alive(pid):
              discard posix.kill(pid.Pid, SIGKILL)
          removeFile(pids)
      # Into a file, not a pipe: a grandchild that outlives the runner would hold a pipe open.
      let outFile = fx / "grand.out"
      let child = startProcess(
        "/bin/sh",
        workingDir = fx,
        env = plainEnv(),
        args = [
          "-c", "out=$1; shift; exec \"$@\" > \"$out\" 2>&1", "sh", outFile, runner,
          "tgrand", "--once", "--timeout:2",
        ],
        options = {},
      )
      var ended = false
      for _ in 1 .. 900:
        if not child.running:
          ended = true
          break
        sleep(100)
      if not ended:
        discard posix.kill(child.processID.Pid, SIGKILL)
      let code = child.waitForExit()
      child.close()
      let output =
        if fileExists(outFile):
          readFile(outFile)
        else:
          ""
      doAssert ended, "runner did not end after the grandchild timeout:\n" & output
      doAssert code == 1 and "0 of 1 passed, 1 FAILED, 0 flaky" in output, output
      doAssert "FAIL   tgrand (timed out after 2s," in output,
        "hanging tree was not reported as timed out:\n" & output
      doAssert "could not be stopped" notin output, output
      doAssert fileExists(pids), "no pid recorded before the limit:\n" & output
      let tree = readFile(pids).splitWhitespace.mapIt(parseInt(it))
      doAssert tree.len == 3,
        "grandchild had not recorded its pid when the limit fired (have " & $tree &
          "):\n" & output
      var left: seq[int] = @[]
      for _ in 1 .. 50:
        left = tree.filterIt(alive(it))
        if left.len == 0:
          break
        sleep(100)
      # tree is test, child, grandchild. A kill of the test process alone leaves the last.
      doAssert tree[2] notin left, "grandchild still running after the timeout"
      doAssert left.len == 0, "a process of the timed-out tree is still running"

main()
