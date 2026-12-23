## Saw fail first: building in the caller's tests/ directory could not open tests/tester.nim.
## Without --skipParentCfg:on in the Nimble fixture, a temporary directory inside
## the checkout started the outer suite instead of running just the two fixture tests.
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
## Saw fail first: the old suggestion put all before tcodegen or repeated all.
## Saw fail first: the asan task put every argument after `all`, so
## `nim asan -- tcodegen` suggested `nim asan all tcodegen`, and a suggestion
## that named tests still said "options without a test name".
## Nim rejects a leading --once itself unless a separator passes it to the task.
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
## Saw fail first: inheriting XDG_CACHE_HOME leaves a run-* folder in the outer cache.
## Runs alone: the pipe probes measure the child deadline after the task probes finish.
## Reading only after exit stalls the 1 MiB writer. An unbounded readAll waits for
## inherited stdout. Stopping on exit loses late output, and stopping on EOF loses
## the exit code. Both waits must time out and leave no waitable child.
## On Windows, not draining through PeekNamedPipe stalls the 1 MiB writer, and leaving
## that wait at once misses the deadline. A child that outlives the deadline is killed
## and reaped, and the failure names the command and the limit.
## Saw fail first: with that loop left at once, largeOutput raised IOError naming the
## large child, and the deadline case took 10ms. With the waiting-for-input guess still
## in the timeout text, the deadline case failed the notin check.
## On Windows, the deadline case holds the live child's handle from before finish and reads its
## exit through that handle only; it never reopens the PID. Under Wine, a deadline of 0 failed
## the floor check (12ms), a ceiling below the run's time failed the ceiling check, a live child
## read as exited failed its check, and an OpenProcess of PID 0 failed the open check. Wine does
## not show two guards: its GetProcessHandleCount reads 0, so removing `p.close()` passes the
## handle check, and removing the reap loop passes the exit check in every run.

import
  std/[
    assertions, monotimes, os, osproc, sequtils, strbasics, strtabs, strutils, sugar,
    tempfiles, times,
  ]
import runnerenv

when defined(windows):
  import std/streams
  from winim/inc/windef import
    DWORD, FALSE, HANDLE, PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_TERMINATE
  from winim/inc/winbase import
    CloseHandle, GetCurrentProcess, GetExitCodeProcess, GetProcessHandleCount,
    OpenProcess, PeekNamedPipe, STILL_ACTIVE, TerminateProcess
else:
  import std/posix

const childSeconds = 120

proc start(command: seq[string], workingDir = "", env = plainEnv()): Process =
  ## Starts a child whose input stays open and is never written.
  startProcess(
    command[0],
    workingDir = workingDir,
    args = command[1 ..^ 1],
    env = env,
    options = {poStdErrToStdOut},
  )

proc finish(
    p: Process, command: seq[string], seconds = childSeconds
): tuple[output: string, code: int] =
  ## Drain merged output through EOF and wait for exit under one deadline.
  ## On timeout, kill the child if still running, reap it and name the command.
  defer:
    p.close()
  let deadline = getMonoTime() + initDuration(seconds = seconds)
  when not defined(windows):
    var fd = TPollfd(fd: p.outputHandle.cint, events: POLLIN)
  var buf = newString(8192)
  while getMonoTime() < deadline:
    var n = -1
    when defined(windows):
      var available: DWORD
      if PeekNamedPipe(HANDLE(p.outputHandle), nil, 0, nil, addr available, nil) == 0:
        n = 0
      elif available > 0:
        n = p.outputStream.readData(addr buf[0], buf.len)
      else:
        sleep(50)
    else:
      # The only reader can take a short read as soon as the pipe is ready.
      if poll(addr fd, 1, 50) > 0:
        n = posix.read(fd.fd, addr buf[0], buf.len)
    if n > 0:
      result.output.add buf.toOpenArray(0, n - 1)
    elif n == 0:
      if not p.running:
        result.code = p.peekExitCode
        return
      os.sleep(50)

  # Bound the reap too, even if the child cannot stop immediately.
  if p.running:
    p.kill()
    for attempt in 1 .. 20:
      os.sleep(10)
      if not p.running:
        break
  raise newException(
    IOError, "still running or holding output after " & $seconds & "s: " & $command
  )

proc run(
    command: seq[string], workingDir: string, env: StringTableRef
): tuple[output: string, code: int] =
  start(command, workingDir, env).finish(command)

when defined(windows):
  if paramCount() >= 1 and paramStr(1) == "--child":
    let kind =
      if paramCount() >= 2:
        paramStr(2)
      else:
        ""
    if kind == "large":
      let chunk = newString(8192)
      var left = 1024 * 1024
      while left > 0:
        stdout.write chunk
        left -= chunk.len
      stdout.flushFile
      quit 0
    elif kind == "hold":
      sleep(30000)
      quit 0
    else:
      quit 2

type Probe =
  tuple[command: seq[string], dir: string, check: proc(output: string, code: int)]

proc runProbes(probes: seq[Probe], env: StringTableRef, errors: var seq[string]) =
  const batchSize = 12
  for first in countup(0, probes.high, batchSize):
    var started: seq[tuple[probe: Probe, child: Process]]
    for i in first ..< min(first + batchSize, probes.len):
      let probe = probes[i]
      try:
        started.add (probe, start(probe.command, probe.dir, env))
      except OSError as e:
        errors.add $probe.command & ": " & e.msg
    var completed: seq[tuple[probe: Probe, output: string, code: int]]
    for (probe, child) in started:
      try:
        let (output, code) = child.finish(probe.command)
        completed.add (probe, output, code)
      except IOError, OSError:
        errors.add $probe.command & ": " & getCurrentExceptionMsg()
    for (probe, output, code) in completed:
      probe.check(output, code)

proc main() =
  let testDir = currentSourcePath().parentDir
  let source = testDir / "tester.nim"
  let root = absolutePath(createTempDir("nimvba-tester-probes-", ""))
  defer:
    removeDir(root)
  let nestedEnv = plainEnv()
  nestedEnv["XDG_CACHE_HOME"] = root / "xdg-cache"
  let runnerSource = root / "tester.nim"
  copyFile(source, runnerSource)

  let clang = defined(linux) and findExe("clang").len > 0
  let nim = getCurrentCompilerExe()
  var errors: seq[string]

  proc runnerPath(name: string): string =
    root / name.addFileExt(ExeExt)

  var firstProbes: seq[Probe]
  for (name, flags) in [
    ("runner", newSeq[string]()),
    ("runnerRelease", @["-d:release"] & (if clang: @["--cc:clang"] else: @[])),
    ("runnerDanger", @["-d:danger"]),
  ]:
    let command =
      @[
        nim,
        "c",
        "--skipParentCfg:on",
        "--skipUserCfg:on",
        "--hints:off",
        "--warnings:off",
        "--nimcache:" & root / "cache" / name,
        "-o:" & runnerPath(name),
      ] & flags & @[runnerSource]
    firstProbes.add (
      command,
      "",
      proc(output: string, code: int) {.closure.} =
        doAssert code == 0, output
      ,
    )

  writeFile(
    root / "tArtifactProbe.nim",
    """
import std/os
echo getAppFilename()
echo getTempDir()
quit 1
""",
  )
  let runner = runnerPath("runner")
  var probes: seq[Probe]
  template queueIn(group, command, dir: untyped, checks: untyped) =
    group.add (
      command,
      dir,
      proc(output {.inject.}: string, code {.inject.}: int) {.closure.} =
        checks,
    )

  template queue(command, dir: untyped, checks: untyped) =
    queueIn(probes, command, dir):
      checks

  let artifactCommand = @[runner, "tArtifactProbe", "--once"]
  var artifacts: array[2, tuple[output: string, code: int]]
  for i in 0 ..< artifacts.len:
    capture i:
      queue(artifactCommand, ""):
        artifacts[i] = (output, code)

  queue(@[runner, "tArtifactProbe", "--compile-only"], ""):
    doAssert code == 0 and "1 of 1 compiled, 0 FAILED" in output, output

  block flakyExit:
    writeFile(
      root / "tFlakyProbe.nim",
      """
import std/os
let stamp = getAppFilename().parentDir / "first-try"
if not fileExists(stamp):
  writeFile(stamp, "")
  quit 1
""",
    )
    queue(@[runner, "tFlakyProbe"], ""):
      if code != 1 or "0 of 1 passed, 0 FAILED, 1 flaky" notin output:
        errors.add "flaky test must return exit 1 and retain the flaky count: " & output

  let taskRoot = root / "task"
  block compilerFlags:
    writeFile(
      root / "tModeProbe.nim",
      """
const mode =
  when defined(danger): "danger"
  elif defined(release): "release"
  else: "debug"
const expected {.strdefine.} = "debug"
doAssert mode == expected, "child build mode was " & mode
when defined(expectClang):
  doAssert defined(clang), "child compiler was not clang"
""",
    )
    let taskTests = taskRoot / "tests"

    # Snapshot the fixture before adding files or package metadata for another probe.
    proc taskFixture(): string =
      result = createTempDir("task-", "", root)
      copyDir(taskRoot, result)

    for (name, mode) in [("runnerRelease", "release"), ("runnerDanger", "danger")]:
      let extra = if mode == "release" and clang: " -d:expectClang" else: ""
      let command = @[
        runnerPath(name), "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra
      ]
      capture mode:
        queue(command, ""):
          if code != 0:
            errors.add "tester did not forward " & mode & " flags: " & output

    createDir(taskTests)
    copyFile(testDir.parentDir / "config.nims", taskRoot / "config.nims")
    createDir(taskRoot / "tools") # config.nims imports it
    copyFile(
      testDir.parentDir / "tools" / "zigcommand.nim",
      taskRoot / "tools" / "zigcommand.nim",
    )
    copyFile(source, taskTests / "tester.nim")
    copyFile(root / "tModeProbe.nim", taskTests / "tModeProbe.nim")
    # With parent configs disabled, point Nim at the fixture root via the selector.
    # The runner selects the test by basename.
    let subdir = taskFixture() / "tests"
    let subdirCommand = @[
      nim,
      "--skipParentCfg:on",
      "--hints:off",
      "test",
      ".." / "tModeProbe.nim",
      "--compile-only",
    ]
    let (log, status) = run(subdirCommand, subdir, nestedEnv)
    doAssert status == 0 and "1 of 1 compiled, 0 FAILED" in log, log

    block privateCache:
      let dir = taskFixture()
      let name = "tCacheProbe" & $getCurrentProcessId()
      writeFile(dir / "tests" / name.addFileExt("nim"), "")
      let outer =
        absolutePath(getEnv("XDG_CACHE_HOME", getTempDir())) / "nim" / "nimvba-tests"
      let before = toSeq(walkDirs(outer / "run-*"))
      let (output, code) =
        run(@[nim, "--skipParentCfg:on", "--hints:off", "test", name], dir, nestedEnv)
      doAssert code == 0 and "1 of 1 passed, 0 FAILED, 0 flaky" in output, output
      for folder in walkDirs(outer / "run-*"):
        # The log identifies this probe even if another runner uses the outer cache.
        doAssert folder in before or not fileExists(folder / name & ".log"),
          "nested nim test left a run-* folder in the outer cache"

    for (taskName, mode) in [("Test", "release"), ("te_ST", "danger")]:
      let compiler =
        if mode == "release" and clang:
          @["--cc:clang"]
        else:
          @[]
      let extra = if compiler.len > 0: " -d:expectClang" else: ""
      let args =
        @[getCurrentCompilerExe(), "--skipParentCfg:on", "-d:" & mode] & compiler &
        @[taskName, "tModeProbe", "--once", "--flags:-d:expected=" & mode & extra]
      capture taskName, mode:
        queueIn(firstProbes, args, taskFixture()):
          if code != 0 or "1 of 1 passed, 0 FAILED, 0 flaky" notin output:
            errors.add "nim " & taskName & " did not forward " & mode & " flags: " &
              output

    writeFile(taskTests / "tShownProbe.nim", "## Needs display: probe\n")
    let task = @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off"]
    for (words, summary) in [
      (@["test"], "2 of 2 passed"),
      (@["test", "all"], "2 of 2 passed"),
      (@["test", "all", "--compile-only"], "2 of 2 compiled, 0 FAILED"),
      (@["test", "all", "--no-display"], "1 of 1 passed"),
      (@["test", "tModeProbe", "--compile-only"], "1 of 1 compiled, 0 FAILED"),
      (@["test", "tModeProbe", "--", "--compile-only"], "1 of 1 compiled, 0 FAILED"),
      (@["test", "all", "--", "--compile-only"], "2 of 2 compiled, 0 FAILED"),
    ]:
      capture words, summary:
        queue(task & words, taskFixture()):
          if code != 0 or summary notin output:
            errors.add "nim " & words.join(" ") & " did not report " & summary & ": " &
              output

    block leadingOptionSuggestions:
      let dir = taskFixture()
      removeFile(dir / "tests" / "tModeProbe.nim")
      removeFile(dir / "tests" / "tShownProbe.nim")
      writeFile(dir / "tests" / "tcodegen.nim", "")
      const
        followsNames = "options follow the test names: nim "
        followsAll = "options without a test name follow `all`: nim "
      for taskName in ["test", "asan"]:
        for (args, suggested) in [
          (@["--", "tcodegen"], @["tcodegen"]),
          (@["--", "all"], @["all"]),
          (@["--once"], @["all", "--once"]),
          (@["--once", "tcodegen"], @["tcodegen", "--once"]),
          (@["--", "--once", "tcodegen"], @["tcodegen", "--once"]),
          (@["--once", "all"], @["all", "--once"]),
        ]:
          let words = @[taskName] & args
          # Nim handles a leading --once before loading config.nims. Use -- to pass
          # that argument list through to the task as well.
          let taskWords =
            if args[0] == "--once":
              @[taskName, "--"] & args
            else:
              words
          let prefix = if suggested[0] == "all": followsAll else: followsNames
          let message =
            "nim " & taskName & ": " & prefix & taskName & " " & suggested.join(" ")
          capture taskName, words, message:
            queue(task & taskWords, dir):
              if code != 2 or output.strip != message:
                errors.add "nim " & words.join(" ") & " returned " & $code & " with " &
                  output.strip & "; expected " & message
          if args[0] == "--once":
            capture taskName, words:
              queue(task & words, dir):
                if code != 1 or "invalid command line option: '--once'" notin output:
                  errors.add "nim " & words.join(" ") &
                    " did not report Nim's option error: " & output

      for args in [@["tcodegen"], @["all"], @["all", "--once"], @["tcodegen", "--once"]]:
        let words = @["test"] & args & "--compile-only"
        capture words:
          queue(task & words, dir):
            if code != 0 or "1 of 1 compiled, 0 FAILED" notin output:
              errors.add "nim " & words.join(" ") & " returned " & $code & ": " & output

    for (words, message) in [
      (
        @["test", "--", "--compile-only"],
        "nim test: options without a test name follow `all`: nim test all --compile-only",
      ),
      (
        @["test", "-", "--once"],
        "nim test: options without a test name follow `all`: nim test all --once",
      ),
      (
        @["asan", "--", "--once"],
        "nim asan: options without a test name follow `all`: nim asan all --once",
      ),
      (
        @["asan", "--", "tcodegen"],
        "nim asan: options follow the test names: nim asan tcodegen",
      ),
      (
        @["asan", "--", "tModeProbe"],
        "nim asan: options follow the test names: nim asan tModeProbe",
      ),
      (
        @["test", "all", "tModeProbe"],
        "nim test: only options follow `all`; to pick tests leave it out: nim test tModeProbe",
      ),
    ]:
      capture words, message:
        queue(task & words, taskFixture()):
          if code != 2 or output.strip != message:
            errors.add "nim " & words.join(" ") & " was not refused with one line: " &
              output

    for (words, message) in [
      (@["test", "all", "--jobs:many"], "--jobs needs a whole number, not 'many'"),
      (@["test", "tModeProbe", "--timeout:-1"], "--timeout needs 0 or more, not -1"),
      (
        @["asan", "all", "--flags:--run"],
        "--flags must not contain --run: " & "the tester runs the tests itself",
      ),
    ]:
      capture words, message:
        queue(task & words, taskFixture()):
          if code != 2 or output.strip != "tester: " & message:
            errors.add "nim " & words.join(" ") & " returned " & $code & ": " & output

    for file in [
      "tests/all.nim", "tests/tall.nim", "tests/windows/all.nim",
      "tests/windows/tall.nim",
    ]:
      let dir = taskFixture()
      createDir(dir / file.parentDir)
      writeFile(dir / file, "")
      # The task names the file with the platform's separator: tests\all.nim on Windows.
      let named = file.replace('/', DirSep)
      capture named:
        queue(task & @["test"], dir):
          if code != 2 or
              "`all` is a reserved word of this task; rename " & named notin output:
            errors.add "nim test did not stop for " & named & ": " & output
    # The package's own Nimble task, without the requirement the probes do not use.
    createDir(taskRoot / "src")
    writeFile(
      taskRoot / "nimvba.nimble",
      readFile(testDir.parentDir / "nimvba.nimble")
        .replace("selfExec \"", "selfExec \"--skipParentCfg:on ").splitLines
        .filterIt(not it.startsWith("requires \"winim"))
        .join("\n"),
    )
    # Without a package list Nimble downloads one, `--offline` or not.
    createDir(taskRoot / "nimble")
    writeFile(taskRoot / "nimble" / "packages_official.json", "[]")
    proc nimble(dir: string): seq[string] =
      @[
        findExe("nimble"),
        "--nimbleDir:" & dir / "nimble",
        "--offline",
        "--nim:" & getCurrentCompilerExe(),
      ]

    block wholeSuite:
      let dir = taskFixture()
      queueIn(firstProbes, nimble(dir) & "test", dir):
        if code != 0 or "2 of 2 passed, 0 FAILED, 0 flaky" notin output:
          errors.add "nimble test did not run the whole suite: " & output

    const refusal =
      "nimble test takes no arguments: give test names and options to `nim test`"
    for words in [
      @["test", "extra"],
      @["test", "--compile-only"],
      @["Test", "extra"],
      @["test", "test"],
      @["test", "all"],
    ]:
      let dir = taskFixture()
      capture words:
        queue(nimble(dir) & words, dir):
          if code == 0 or refusal notin output.splitLines or "passed" in output:
            errors.add "nimble " & words.join(" ") & " was not refused: " & output
    removeFile(taskRoot / "nimvba.nimble")
    removeFile(taskTests / "tShownProbe.nim")

    if clang:
      writeFile(
        taskTests / "tFlags.nim",
        """
const probeText {.strdefine.} = ""
static:
  doAssert defined(probeFlag), "missing requested probeFlag"
  doAssert probeText == "with space"
  doAssert defined(clang) and defined(useMalloc) and defined(noSignalHandler)
{.emit: "#if !__has_feature(address_sanitizer)\n#error Missing ASan instrumentation\n#endif".}
""",
      )
      # Compile instrumented objects even when the optional ASan runtime is unavailable.
      let command = @[
        getCurrentCompilerExe(),
        "--skipParentCfg:on",
        "--hints:off",
        "asan",
        ".." / "tFlags",
        "--compile-only",
        "--flags:-d:probeFlag -d:probeText='with space' --noLinking:on",
      ]
      queueIn(firstProbes, command, taskFixture() / "tests"):
        if code != 0 or "1 of 1 compiled, 0 FAILED" notin output:
          errors.add "nim asan did not pass caller and sanitizer flags to tFlags: " &
            output

  # Start the independent task builds alongside the standalone runners.
  runProbes(firstProbes, nestedEnv, errors)
  block selection:
    for (args, diagnostic) in [
      (@["tArtifactProbe", "typo", "--compile-only"], "no test named typo"),
      (@["tArtifactProbe", "--only-timing"], "no tests to run"),
      (@["tArtifactProbe", "--typo", "--compile-only"], "unknown option --typo"),
    ]:
      let command = @[runner] & args
      capture diagnostic:
        queue(command, ""):
          doAssert code == 2 and diagnostic in output, output

  writeFile(
    taskRoot / "tests" / "tester.nim",
    """
import std/[compilesettings, os]
const cache = querySetting(SingleValueSetting.nimcacheDir)
const testerRequiredFlags {.strdefine.} = ""
echo getAppFilename()
echo cache
echo "required flags=", testerRequiredFlags
for arg in commandLineParams(): echo arg
""",
  )
  let selection = @["tModeProbe", "--once"]
  let sanitizerFlags =
    "--cc:clang -d:useMalloc -d:noSignalHandler --debugger:native " &
    "--passC:-fsanitize=address --passC:-fno-omit-frame-pointer --passL:-fsanitize=address"
  let taskModes = [
    ("ASan", selection, @["required flags=" & sanitizerFlags] & selection),
    ("test", newSeq[string](), @["required flags="]),
  ]
  var taskArtifacts: array[2, array[2, tuple[output: string, code: int]]]
  var artifactProbes: seq[Probe]
  for taskIndex, (taskName, runnerArgs, _) in taskModes:
    let command = nim & @["--skipParentCfg:on", "--hints:off", taskName] & runnerArgs
    for i in 0 ..< taskArtifacts[taskIndex].len:
      capture taskIndex, i:
        queueIn(artifactProbes, command, taskRoot):
          taskArtifacts[taskIndex][i] = (output, code)

  runProbes(artifactProbes & probes, nestedEnv, errors)
  block concurrentArtifacts:
    let (aOutput, aCode) = artifacts[0]
    let (bOutput, bCode) = artifacts[1]
    let a = aOutput.splitLines.filterIt(it.len > 0)
    let b = bOutput.splitLines.filterIt(it.len > 0)
    if aCode != 1 or bCode != 1 or a.len != 4 or b.len != 4 or a[0] == b[0] or
        a[1] == b[1] or a[2] == b[2]:
      errors.add "concurrent tester invocations shared artifacts: " & $a & " / " & $b

  block concurrentTaskExecutables:
    for i, (taskName, _, expected) in taskModes:
      let (aOutput, aCode) = taskArtifacts[i][0]
      let (bOutput, bCode) = taskArtifacts[i][1]
      let a = aOutput.splitLines.filterIt(it.len > 0)
      let b = bOutput.splitLines.filterIt(it.len > 0)
      let output = $a & " / " & $b
      if aCode != 0 or bCode != 0 or a.len < 2 or b.len < 2:
        errors.add "concurrent nim " & taskName & " tasks failed: " & output
      else:
        if a[0] == b[0] or a[1] == b[1]:
          errors.add "concurrent nim " & taskName & " tasks shared runner paths: " &
            output
        if a[2 ..^ 1] != expected or b[2 ..^ 1] != expected:
          errors.add "nim " & taskName &
            " did not forward the expected runner arguments: " & output

  when defined(posix):
    block failedReservation:
      let bin = taskRoot / "bin"
      createDir(bin)
      let reserve = bin / "mktemp"
      let unreserved = taskRoot / "unreserved"
      createDir(unreserved)
      writeFile(
        reserve, "#!/bin/sh\nprintf '%s\\n' " & quoteShell(unreserved) & "\nexit 1\n"
      )
      setFilePermissions(reserve, {fpUserRead, fpUserWrite, fpUserExec})
      nestedEnv["PATH"] = bin & PathSep & getEnv("PATH")
      for taskName in ["test", "asan"]:
        let (output, code) = run(
          @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", taskName],
          taskRoot,
          nestedEnv,
        )
        if code == 0 or "could not create a temporary test runner directory" notin output:
          errors.add "nim " & taskName &
            " ignored a failed runner directory reservation: " & output

  doAssert errors.len == 0, errors.join("\n")

main()

when defined(posix):
  proc checkTimeout(script: string) =
    let command = @["/bin/sh", "-c", script]
    let p = start(command)
    let started = getMonoTime()
    try:
      discard p.finish(command, 1)
      doAssert false, "missed child deadline: " & script
    except IOError as e:
      doAssert $command in e.msg, e.msg
    let elapsed = getMonoTime() - started
    doAssert elapsed.inMilliseconds in 1000 ..< 3000, "child deadline took " & $elapsed
    var status: cint
    doAssert waitpid(p.processID.Pid, status, WNOHANG) == -1 and errno == ECHILD,
      "timed-out child was not reaped: " & script

  block largeOutput:
    let command = @["/bin/sh", "-c", "dd if=/dev/zero bs=1024 count=1024 2>/dev/null"]
    let (output, code) = start(command).finish(command, 3)
    doAssert code == 0 and output == repeat(char(0), 1024 * 1024), "lost child output"

  block delayedOutput:
    let command = @["/bin/sh", "-c", "(sleep 1; printf tail) & exit 7"]
    doAssert start(command).finish(command, 3) == ("tail", 7), "lost output after exit"
    checkTimeout("(sleep 4; printf tail) & exit 7")

  block earlyEof:
    # posix_spawn can leave the original writer open alongside stdout and stderr.
    const closeOutput = "exec >&- 2>&- 3>&- 4>&- 5>&- 6>&- 7>&- 8>&- 9>&-; "
    let command = @["/bin/sh", "-c", closeOutput & "sleep 1; exit 7"]
    doAssert start(command).finish(command, 3) == ("", 7), "lost exit code after EOF"
    checkTimeout(closeOutput & "exec sleep 4")

  block inheritedOutput:
    for script in ["sleep 4 &", "sleep 4 & wait"]:
      checkTimeout(script)

when defined(windows):
  proc childExited(h: HANDLE): bool =
    ## Reads the exit through a handle the test holds: its PID cannot be reused while it is open.
    var code: DWORD
    doAssert GetExitCodeProcess(h, addr code) != 0, "cannot read the child's exit"
    result = code != STILL_ACTIVE

  proc openHandles(): DWORD =
    ## The number of handles this process holds, to compare before and after a run.
    var count: DWORD
    doAssert GetProcessHandleCount(GetCurrentProcess(), addr count) != 0,
      "cannot count the runner's handles"
    result = count

  block largeOutput:
    let command = @[getAppFilename(), "--child", "large"]
    let (output, code) = start(command).finish(command, 15)
    doAssert code == 0 and output == repeat(char(0), 1024 * 1024), "lost child output"

  let handles = openHandles()
  block deadline:
    let command = @[getAppFilename(), "--child", "hold"]
    let p = start(command)
    # Open the live child before finish: finish closes the runner's handle, and a closed PID can
    # be reused. The cleanup and the exit check both use this handle, never the PID.
    let child = OpenProcess(
      PROCESS_QUERY_LIMITED_INFORMATION or PROCESS_TERMINATE, FALSE, DWORD(p.processID)
    )
    doAssert child != 0, "cannot open the live child: " & $command
    defer:
      discard TerminateProcess(child, 1)
      discard CloseHandle(child)
    doAssert not childExited(child), "a live child reads as exited: " & $command
    let started = getMonoTime()
    try:
      discard p.finish(command, 1)
      doAssert false, "missed child deadline: " & $command
    except IOError as e:
      doAssert $command in e.msg, e.msg
      doAssert "after 1s" in e.msg, e.msg
      doAssert "waiting for input?" notin e.msg, e.msg
    let elapsed = getMonoTime() - started
    doAssert elapsed.inMilliseconds in 1000 ..< 15000, "child deadline took " & $elapsed
    doAssert childExited(child), "timed-out child was not reaped: " & $command
  doAssert openHandles() == handles,
    "the runner kept " & $(openHandles() - handles) & " handles after the deadline case"
