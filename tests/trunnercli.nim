## Sharing the run directory, ignoring flaky exits, or dropping child compiler flags
## makes the corresponding probe fail. Restoring the task's default executable path
## or dropping options before `nim test` fails the task probes. Ignoring a failed
## directory reservation runs the test using an unreserved directory. Forwarding
## the option separator to the runner breaks options-only task invocations.
## Matching only lowercase `test` loses the arguments to `Test` and `te_ST`.
## Restoring the standalone `asan` build shares the runner executable and cache and
## drops the selected tests. Skipping reservation failure handling lets `asan` build.
## Replacing caller flags with the ASan flags makes tFlags fail to compile.
## Removing selection checks accepts a typo or an empty run. Removing the compile-only
## return executes the deliberately failing artifact probe.
## Keeping the flaky probe's stamp in its temporary directory makes every attempt fail.

import std/[os, osproc, strutils, tempfiles]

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
    let (output, code) = execCmdEx(quoteShellCommand(@[getCurrentCompilerExe()] & args))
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
      let (output, code) = execCmdEx(quoteShellCommand(@[runner] & args))
      doAssert code == 2 and diagnostic in output, output

    let (output, code) = execCmdEx(quoteShellCommand([runner, "tArtifactProbe", "--compile-only"]))
    doAssert code == 0 and "1 of 1 compiled, 0 FAILED" in output, output

  block concurrentArtifacts:
    let command = @[runner, "tArtifactProbe", "--once"]
    let first = startProcess(command[0], args = command[1..^1], options = {poStdErrToStdOut})
    let second = startProcess(command[0], args = command[1..^1], options = {poStdErrToStdOut})
    let (a, aCode) = first.readLines()
    let (b, bCode) = second.readLines()
    first.close()
    second.close()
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
    let (output, code) = execCmdEx(quoteShellCommand([runner, "tFlakyProbe"]))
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
      let (output, code) = execCmdEx(quoteShellCommand(
        [exe, "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra]))
      if code != 0:
        errors.add "tester did not forward " & mode & " flags: " & output

    let taskTests = root / "tests"
    createDir(taskTests)
    copyFile(testDir.parentDir / "config.nims", root / "config.nims")
    copyFile(source, taskTests / "tester.nim")
    copyFile(root / "tModeProbe.nim", taskTests / "tModeProbe.nim")
    for (taskName, mode) in [("Test", "release"), ("te_ST", "danger")]:
      let compiler = if mode == "release" and clang: @["--cc:clang"] else: @[]
      let extra = if compiler.len > 0: " -d:expectClang" else: ""
      let args = @[getCurrentCompilerExe(), "--skipParentCfg:on", "-d:" & mode] & compiler &
        @[taskName, "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra]
      let (output, code) = execCmdEx(quoteShellCommand(args), workingDir = root)
      if code != 0 or "1 of 1 passed, 0 FAILED, 0 flaky" notin output:
        errors.add "nim " & taskName & " did not forward " & mode & " flags: " & output

    let (output, code) = execCmdEx(quoteShellCommand([getCurrentCompilerExe(),
      "--skipParentCfg:on", "test", "--", "--no-display", "--compile-only"]), workingDir = root)
    if code != 0 or "1 of 1 compiled, 0 FAILED" notin output:
      errors.add "nim test did not accept options without a test name: " & output

    if clang:
      writeFile(taskTests / "tFlags.nim", """
const reviewText {.strdefine.} = ""
static:
  doAssert defined(reviewFlag), "missing requested reviewFlag"
  doAssert reviewText == "with space"
  doAssert defined(clang) and defined(useMalloc) and defined(noSignalHandler)
{.emit: "#if !__has_feature(address_sanitizer)\n#error Missing ASan instrumentation\n#endif".}
""")
      # Compile instrumented objects even when the optional ASan runtime is unavailable.
      let (output, code) = execCmdEx(quoteShellCommand([getCurrentCompilerExe(),
        "--skipParentCfg:on", "--hints:off", "asan", "tFlags", "--compile-only",
        "--flags:-d:reviewFlag -d:reviewText='with space' --noLinking:on"]), workingDir = root)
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
      let first = startProcess(nim, workingDir = root, args = args, options = {poStdErrToStdOut})
      let second = startProcess(nim, workingDir = root, args = args, options = {poStdErrToStdOut})
      let (a, aCode) = first.readLines()
      let (b, bCode) = second.readLines()
      first.close()
      second.close()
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
        let (output, code) = execCmdEx(quoteShellCommand(
          [getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", taskName]),
              workingDir = root)
        if code == 0 or "could not create a temporary test runner directory" notin output:
          errors.add "nim " & taskName & " ignored a failed runner directory reservation: " & output

  doAssert errors.len == 0, errors.join("\n")

main()
