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
## Runs alone: the exit-124 probe must start and finish before the test timeout.

import std/[assertions, os, osproc, sequtils, strutils, tempfiles]
when defined(linux):
  import std/posix

  proc alive(pid: int): bool =
    ## A zombie has ended; it only waits for its parent.
    try:
      result = readFile("/proc/" & $pid & "/stat").rsplit(')', 1)[1].strip[0] != 'Z'
    except IOError, OSError:
      result = false

proc main() =
  let testDir = currentSourcePath().parentDir
  let fx = createTempDir("nimvba-ttester-", "")
  defer: removeDir(fx)
  let tests = fx / "tests"
  let spaced = fx / "dir with space"
  let state = fx / "state"
  for d in [tests, spaced, state]: createDir(d)
  copyFile(testDir / "tester.nim", tests / "tester.nim")
  writeFile(spaced / "spacemod.nim", "proc spaced*(): int = 7\n")
  writeFile(tests / "tquoted.nim", """
import spacemod
const label {.strdefine.} = ""
static:
  doAssert label == "C:\\dir with \"spaces\"", "quoted definition changed: " & label
doAssert spaced() == 7
""")
  # Each records its temporary directory; it must be empty, and is left with a file in it.
  writeFile(tests / "probe.nim", """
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
""")
  for n in ["ta", "tb"]:
    writeFile(tests / n & ".nim", "include probe\n")
  writeFile(tests / "tflaky.nim", """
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
""")

  let runner = fx / "tester".addFileExt(ExeExt)
  proc invoke(exe: string; args: seq[string]): (string, int) =
    let child = startProcess(exe, workingDir = fx, args = args, options = {poStdErrToStdOut})
    defer: child.close()
    let (lines, code) = child.readLines()
    result = (lines.join("\n"), code)

  let (build, buildCode) = invoke(getCurrentCompilerExe(), @["c", "--skipParentCfg:on",
    "--skipUserCfg:on", "--hints:off", "--warnings:off", "--nimcache:" & fx / "runner-cache",
    "-o:" & runner, tests / "tester.nim"])
  doAssert buildCode == 0, build
  putEnv("FX_STATE", state)
  putEnv("XDG_CACHE_HOME", fx / "cache")
  let cache = fx / "cache" / "nim" / "nimvba-tests"
  let quotedFlags = " \t--path:\"" & spaced & "\"  -d:label='C:\\dir with \"spaces\"'"

  block timeoutAndExit:
    let exitProbe = tests / "t124.nim"
    let timeoutProbe = tests / "tslow.nim"
    writeFile(exitProbe, "quit 124\n")
    writeFile(timeoutProbe, "import std/os\nsleep 10_000\n")
    defer:
      removeFile(exitProbe)
      removeFile(timeoutProbe)
    let (output, code) = invoke(runner, @["t124", "tslow", "--jobs:2", "--once", "--timeout:2"])
    doAssert code == 1 and "0 of 2 passed, 2 FAILED, 0 flaky" in output, output
    doAssert "FAIL   t124 (exit 124," in output, "exit 124 was reported as a timeout:\n" & output
    doAssert "FAIL   tslow (timed out after 2s," in output,
      "sleeping test was not reported as timed out:\n" & output

  block quotedFlagsAndFlakyRetry:
    let (out1, code1) = invoke(runner, @["--jobs:1", "--flags:" & quotedFlags])
    doAssert "PASS   tquoted" in out1, out1
    doAssert code1 == 1 and "FLAKY  tflaky (first run exit 3" in out1, out1
    doAssert "FIRST-RUN-DIAGNOSTIC" in out1, "the failing run's output is not shown:\n" & out1
    let firstRun = toSeq(walkDirs(cache / "run-*")).filterIt(fileExists(it / "tflaky.fail.log"))[0]
    doAssert "FIRST-RUN-DIAGNOSTIC" in readFile(firstRun / "tflaky.fail.log")
    doAssert "retry passed" in readFile(firstRun / "tflaky.log")

    let (out2, code2) = invoke(runner, @["ta", "tflaky", "--jobs:1"])
    doAssert code2 == 0 and "2 of 2 passed" in out2, out2
    let otherRuns = toSeq(walkDirs(cache / "run-*")).filterIt(it != firstRun and
      fileExists(it / "ta.log"))
    doAssert otherRuns.len == 1, $otherRuns
    doAssert not fileExists(otherRuns[0] / "tflaky.fail.log"), "a stale failure log was used"
    doAssert fileExists(firstRun / "tflaky.fail.log"), "the earlier invocation lost its log"
    let dirs = readFile(state / "dirs").strip.splitLines
    # A compile and a run for ta, tb, two tflaky attempts, then ta and tflaky again.
    doAssert dirs.len == 12, $dirs
    doAssert dirs.deduplicate.len == dirs.len, "a temporary directory was shared: " & $dirs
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
    copyFile(testDir.parentDir / "tools" / "zigcommand.nim", fx / "tools" / "zigcommand.nim")
    let (output, code) = invoke(getCurrentCompilerExe(), @["--skipParentCfg:on", "test",
      "tquoted", "--compile-only", "--flags:" & quotedFlags])
    doAssert code == 0 and "1 of 1 compiled, 0 FAILED" in output, output

  when defined(linux):
    block stoppedNativeRun:
      # The test records its pid and its parent's (the runner's `--exec` wrapper), then sleeps.
      let pids = state / "sleep.pids"
      let sleeper = tests / "tstopsleep.nim"
      writeFile(sleeper, "import std/[os, posix]\n" &
        "writeFile(getEnv(\"FX_STATE\") / \"sleep.pids.tmp\", " &
        "$getCurrentProcessId() & \" \" & $getppid())\n" &
        "moveFile(getEnv(\"FX_STATE\") / \"sleep.pids.tmp\", getEnv(\"FX_STATE\") / " &
        "\"sleep.pids\")\nsleep 120_000\n")
      let child = startProcess(runner, workingDir = fx, args = ["tstopsleep", "--once",
        "--timeout:180"], options = {poParentStreams})
      var children: seq[int]
      defer:
        if child.running:
          discard posix.kill(child.processID.Pid, SIGKILL)
          discard child.waitForExit()
        child.close()
        for pid in children: discard posix.kill(pid.Pid, SIGKILL)
        removeFile(sleeper)
      for _ in 1 .. 1200:
        if fileExists(pids) or not child.running: break
        sleep(100)
      doAssert fileExists(pids) and child.running, "the sleeping test did not start"
      children = readFile(pids).splitWhitespace.mapIt(parseInt(it))
      discard posix.kill(child.processID.Pid, SIGTERM)
      for _ in 1 .. 300:
        if not child.running: break
        sleep(100)
      doAssert not child.running, "runner did not exit after SIGTERM"
      let code = child.waitForExit()
      doAssert code == 143, "SIGTERM exited " & $code
      var left: seq[int]
      for _ in 1 .. 50:
        left = children.filterIt(alive(it))
        if left.len == 0: break
        sleep(100)
      doAssert left.len == 0, "processes left after SIGTERM (test, --exec): " & $left

main()
