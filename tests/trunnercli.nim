## Sharing the run directory, ignoring flaky exits, or dropping child compiler flags
## makes the corresponding probe fail. Restoring the task's default executable path
## or dropping options before `nim test` fails the task probes. Ignoring a failed
## directory reservation runs the test using an unreserved directory.
## Matching only lowercase `test` loses the arguments to `Test` and `te_ST`.
## Spellings of the tasks: keeping the word `all` hands it to the runner as a test name;
## forwarding `--` after a name or after `all` makes the runner reject it; dropping the
## refusal of names after `all` runs one file instead of all; dropping the refusal of a
## leading option lets `nim test -- <option>` run (and wait for input); dropping the
## reserved-name check lets a test file called all or tall be run or ignored silently. The
## check expects the file named with the platform's separator (tests\all.nim on Windows).
## Saw fail first: with the task naming the file with `\` on Linux, the check comparing the
## file as written failed with "nim test did not stop for tests/all.nim".
## Dropping the argument check of the Nimble task, or matching only lowercase `test`
## there, runs the suite and ignores what follows; running fewer than all tests there
## changes its summary.
## Task children get an input that stays open and is never written, so a spelling that
## reads it reaches the deadline and fails.
## Restoring the standalone `asan` build shares the runner executable and cache and
## drops the selected tests. Skipping reservation failure handling lets `asan` build.
## Replacing caller flags with the ASan flags makes tFlags fail to compile.
## Using selfExec to build and run in one step turns status 2 into status 1 with a traceback.
## Removing selection checks accepts a typo or an empty run. Removing the compile-only
## return executes the deliberately failing artifact probe.
## Keeping the flaky probe's stamp in its temporary directory makes every attempt fail.

import std/[os, osproc, sequtils, streams, strutils, tempfiles, times]
import runnerenv

const childSeconds = 120

proc start(command: seq[string]; workingDir = ""): Process =
  ## Starts a child whose input stays open and is never written.
  startProcess(command[0], workingDir = workingDir, args = command[1..^1],
    env = plainEnv(), options = {poStdErrToStdOut})

proc finish(p: Process; command: seq[string]): tuple[output: string; code: int] =
  ## Output and exit code; a child still running after `childSeconds` is killed and fails.
  let deadline = epochTime() + childSeconds
  while p.running:
    if epochTime() > deadline:
      p.kill()
      discard p.waitForExit()
      doAssert false, "still running after " & $childSeconds &
        "s (waiting for input?): " & $command
    sleep(50)
  result = (p.outputStream.readAll, p.peekExitCode)
  p.close()

proc run(command: seq[string]; workingDir = ""): tuple[output: string; code: int] =
  start(command, workingDir).finish(command)

proc main() =
  let testDir = currentSourcePath().parentDir
  let source = testDir / "tester.nim"
  let root = createTempDir("nimvba-tester-probes-", "")
  defer: removeDir(root)
  let runnerSource = root / "tester.nim"
  copyFile(source, runnerSource)

  proc buildRunner(name: string; flags: seq[string]): string =
    result = root / name.addFileExt(ExeExt)
    let args = @["c", "--skipParentCfg:on", "--skipUserCfg:on", "--hints:off",
      "--warnings:off", "--nimcache:" & root / "cache" / name, "-o:" & result] & flags & @[runnerSource]
    let (output, code) = run(@[getCurrentCompilerExe()] & args)
    doAssert code == 0, output

  writeFile(root / "tArtifactProbe.nim", """
import std/os
echo getAppFilename()
echo getTempDir()
quit 1
""")
  let runner = buildRunner("runner", @[])
  var errors: seq[string]
  block selection:
    for (args, diagnostic) in [
      (@["tArtifactProbe", "typo", "--compile-only"], "no test named typo"),
      (@["tArtifactProbe", "--only-timing"], "no tests to run"),
      (@["tArtifactProbe", "--typo", "--compile-only"], "unknown option --typo")]:
      let (output, code) = run(@[runner] & args)
      doAssert code == 2 and diagnostic in output, output

    let (output, code) = run(@[runner, "tArtifactProbe", "--compile-only"])
    doAssert code == 0 and "1 of 1 compiled, 0 FAILED" in output, output

  block concurrentArtifacts:
    let command = @[runner, "tArtifactProbe", "--once"]
    let first = start(command)
    let second = start(command)
    let (aOutput, aCode) = first.finish(command)
    let (bOutput, bCode) = second.finish(command)
    let a = aOutput.splitLines.filterIt(it.len > 0)
    let b = bOutput.splitLines.filterIt(it.len > 0)
    if aCode != 1 or bCode != 1 or a.len != 4 or b.len != 4 or
        a[0] == b[0] or a[1] == b[1] or a[2] == b[2]:
      errors.add "concurrent tester invocations shared artifacts: " & $a & " / " & $b

  block flakyExit:
    writeFile(root / "tFlakyProbe.nim", """
import std/os
let stamp = getAppFilename().parentDir / "first-try"
if not fileExists(stamp):
  writeFile(stamp, "")
  quit 1
""")
    let (output, code) = run(@[runner, "tFlakyProbe"])
    if code != 1 or "0 of 1 passed, 0 FAILED, 1 flaky" notin output:
      errors.add "flaky test must return exit 1 and retain the flaky count: " & output

  block compilerFlags:
    writeFile(root / "tModeProbe.nim", """
const mode =
  when defined(danger): "danger"
  elif defined(release): "release"
  else: "debug"
const expected {.strdefine.} = "debug"
doAssert mode == expected, "child build mode was " & mode
when defined(expectClang):
  doAssert defined(clang), "child compiler was not clang"
""")
    let clang = defined(linux) and findExe("clang").len > 0
    let release = buildRunner("runnerRelease", @["-d:release"] &
      (if clang: @["--cc:clang"] else: @[]))
    let danger = buildRunner("runnerDanger", @["-d:danger"])
    for (exe, mode) in [(release, "release"), (danger, "danger")]:
      let extra = if mode == "release" and clang: " -d:expectClang" else: ""
      let (output, code) = run(
        @[exe, "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra])
      if code != 0:
        errors.add "tester did not forward " & mode & " flags: " & output

    let taskTests = root / "tests"
    createDir(taskTests)
    copyFile(testDir.parentDir / "config.nims", root / "config.nims")
    createDir(root / "tools") # config.nims imports it
    copyFile(testDir.parentDir / "tools" / "zigcommand.nim", root / "tools" / "zigcommand.nim")
    copyFile(source, taskTests / "tester.nim")
    copyFile(root / "tModeProbe.nim", taskTests / "tModeProbe.nim")
    for (taskName, mode) in [("Test", "release"), ("te_ST", "danger")]:
      let compiler = if mode == "release" and clang: @["--cc:clang"] else: @[]
      let extra = if compiler.len > 0: " -d:expectClang" else: ""
      let args = @[getCurrentCompilerExe(), "--skipParentCfg:on", "-d:" & mode] & compiler &
        @[taskName, "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra]
      let (output, code) = run(args, root)
      if code != 0 or "1 of 1 passed, 0 FAILED, 0 flaky" notin output:
        errors.add "nim " & taskName & " did not forward " & mode & " flags: " & output

    writeFile(taskTests / "tShownProbe.nim", "## Needs display: probe\n")
    let task = @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off"]
    for (words, summary) in [
        (@["test"], "2 of 2 passed"),
        (@["test", "all"], "2 of 2 passed"),
        (@["test", "all", "--compile-only"], "2 of 2 compiled, 0 FAILED"),
        (@["test", "all", "--no-display"], "1 of 1 passed"),
        (@["test", "tModeProbe", "--compile-only"], "1 of 1 compiled, 0 FAILED"),
        (@["test", "tModeProbe", "--", "--compile-only"], "1 of 1 compiled, 0 FAILED"),
        (@["test", "all", "--", "--compile-only"], "2 of 2 compiled, 0 FAILED")]:
      let (output, code) = run(task & words, root)
      if code != 0 or summary notin output:
        errors.add "nim " & words.join(" ") & " did not report " & summary & ": " & output

    for (words, message) in [
        (@["test", "--", "--compile-only"],
          "nim test: options without a test name follow `all`: nim test all --compile-only"),
        (@["test", "-", "--once"],
          "nim test: options without a test name follow `all`: nim test all --once"),
        (@["asan", "--", "--once"],
          "nim asan: options without a test name follow `all`: nim asan all --once"),
        (@["test", "all", "tModeProbe"],
          "nim test: only options follow `all`; to pick tests leave it out: nim test tModeProbe")]:
      let (output, code) = run(task & words, root)
      if code != 2 or output.strip != message:
        errors.add "nim " & words.join(" ") & " was not refused with one line: " & output

    for (words, message) in [
        (@["test", "all", "--jobs:many"], "--jobs needs a whole number, not 'many'"),
        (@["test", "tModeProbe", "--timeout:-1"], "--timeout needs 0 or more, not -1"),
        (@["asan", "all", "--flags:--run"], "--flags must not contain --run: " &
          "the tester runs the tests itself")]:
      let (output, code) = run(task & words, root)
      if code != 2 or output.strip != "tester: " & message:
        errors.add "nim " & words.join(" ") & " returned " & $code & ": " & output

    for file in ["tests/all.nim", "tests/tall.nim", "tests/windows/all.nim",
        "tests/windows/tall.nim"]:
      createDir(root / file.parentDir)
      writeFile(root / file, "")
      let (output, code) = run(task & @["test"], root)
      # The task names the file with the platform's separator: tests\all.nim on Windows.
      let named = file.replace('/', DirSep)
      if code != 2 or "`all` is a reserved word of this task; rename " & named notin output:
        errors.add "nim test did not stop for " & named & ": " & output
      removeFile(root / file)
    # The package's own Nimble task, without the requirement the probes do not use.
    createDir(root / "src")
    writeFile(root / "nimvba.nimble", readFile(testDir.parentDir / "nimvba.nimble")
      .splitLines.filterIt(not it.startsWith("requires \"winim")).join("\n"))
    # Without a package list Nimble downloads one, `--offline` or not.
    createDir(root / "nimble")
    writeFile(root / "nimble" / "packages_official.json", "[]")
    let nimble = @[findExe("nimble"), "--nimbleDir:" & root / "nimble", "--offline",
      "--nim:" & getCurrentCompilerExe()]
    block wholeSuite:
      let (output, code) = run(nimble & "test", root)
      if code != 0 or "2 of 2 passed, 0 FAILED, 0 flaky" notin output:
        errors.add "nimble test did not run the whole suite: " & output

    const refusal =
      "nimble test takes no arguments: give test names and options to `nim test`"
    for words in [@["test", "extra"], @["test", "--compile-only"], @["Test", "extra"],
        @["test", "test"], @["test", "all"]]:
      let (output, code) = run(nimble & words, root)
      if code == 0 or refusal notin output.splitLines or "passed" in output:
        errors.add "nimble " & words.join(" ") & " was not refused: " & output
    removeFile(root / "nimvba.nimble")
    removeFile(taskTests / "tShownProbe.nim")

    if clang:
      writeFile(taskTests / "tFlags.nim", """
const probeText {.strdefine.} = ""
static:
  doAssert defined(probeFlag), "missing requested probeFlag"
  doAssert probeText == "with space"
  doAssert defined(clang) and defined(useMalloc) and defined(noSignalHandler)
{.emit: "#if !__has_feature(address_sanitizer)\n#error Missing ASan instrumentation\n#endif".}
""")
      # Compile instrumented objects even when the optional ASan runtime is unavailable.
      let (output, code) = run(@[getCurrentCompilerExe(),
        "--skipParentCfg:on", "--hints:off", "asan", "tFlags", "--compile-only",
        "--flags:-d:probeFlag -d:probeText='with space' --noLinking:on"], root)
      if code != 0 or "1 of 1 compiled, 0 FAILED" notin output:
        errors.add "nim asan did not pass caller and sanitizer flags to tFlags: " & output

  block concurrentTaskExecutables:
    writeFile(root / "tests" / "tester.nim", """
import std/[compilesettings, os]
const cache = querySetting(SingleValueSetting.nimcacheDir)
const testerRequiredFlags {.strdefine.} = ""
echo getAppFilename()
echo cache
echo "required flags=", testerRequiredFlags
for arg in commandLineParams(): echo arg
""")
    let selection = @["tModeProbe", "--once"]
    let sanitizerFlags = "--cc:clang -d:useMalloc -d:noSignalHandler --debugger:native " &
      "--passC:-fsanitize=address --passC:-fno-omit-frame-pointer --passL:-fsanitize=address"
    let nim = getCurrentCompilerExe()
    for (taskName, runnerArgs, expected) in [
        ("ASan", selection, @["required flags=" & sanitizerFlags] & selection),
        ("test", @[], @["required flags="])]:
      let args = @["--skipParentCfg:on", "--hints:off", taskName] & runnerArgs
      let command = nim & args
      let first = start(command, root)
      let second = start(command, root)
      let (aOutput, aCode) = first.finish(command)
      let (bOutput, bCode) = second.finish(command)
      let a = aOutput.splitLines.filterIt(it.len > 0)
      let b = bOutput.splitLines.filterIt(it.len > 0)
      let output = $a & " / " & $b
      if aCode != 0 or bCode != 0 or a.len < 2 or b.len < 2:
        errors.add "concurrent nim " & taskName & " tasks failed: " & output
      else:
        if a[0] == b[0] or a[1] == b[1]:
          errors.add "concurrent nim " & taskName & " tasks shared runner paths: " & output
        if a[2..^1] != expected or b[2..^1] != expected:
          errors.add "nim " & taskName & " did not forward the expected runner arguments: " & output

  when defined(posix):
    block failedReservation:
      let bin = root / "bin"
      createDir(bin)
      let reserve = bin / "mktemp"
      let unreserved = root / "unreserved"
      createDir(unreserved)
      writeFile(reserve, "#!/bin/sh\nprintf '%s\\n' " & quoteShell(unreserved) & "\nexit 1\n")
      setFilePermissions(reserve, {fpUserRead, fpUserWrite, fpUserExec})
      let path = getEnv("PATH")
      putEnv("PATH", bin & PathSep & path)
      defer: putEnv("PATH", path)
      for taskName in ["test", "asan"]:
        let (output, code) = run(
          @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", taskName], root)
        if code == 0 or "could not create a temporary test runner directory" notin output:
          errors.add "nim " & taskName & " ignored a failed runner directory reservation: " & output

  doAssert errors.len == 0, errors.join("\n")

main()
