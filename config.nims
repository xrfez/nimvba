# Library configuration and development tasks. Run tasks as `nim <task>`.

import std/[os, strutils]

switch("path", thisDir() & "/src")
switch("mm", "orc")

when defined(dll):
  switch("app", "lib")
  switch("noMain", "")
  switch("define", "release")

# begin Nimble config (version 2)
when withDir(thisDir(), system.fileExists("nimble.paths")):
  include "nimble.paths"
# end Nimble config

const main = "src/nimvba.nim"

proc winX64Flags(): seq[string] =
  ## Compiler flags that cross-compile for 64-bit Windows with Zig as the C compiler and
  ## linker. The one definition: `winRelease` and `buildProbe` use it, and the test runner
  ## reads it through `nim winFlags` for files marked `## Under Wine`.
  let zigcc = thisDir() / "tools" / "zigcc"
  @["--cc:clang", "--clang.exe:" & zigcc, "--clang.linkerexe:" & zigcc, "--os:windows",
    "--cpu:amd64", "--passC:-target x86_64-windows-gnu", "--passL:-target x86_64-windows-gnu"]

task winRelease, "Cross-compile the mylib example as a Windows x64 DLL with Zig":
  let temp = getTempDir()
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  var cmd = "c"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim"

task winCheck, "Cross-compile the DLL checker as bin/nimvbacheck.exe with Zig":
  let temp = getTempDir()
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  var cmd = "c"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " -d:release -o:bin/nimvbacheck.exe tools/nimvbacheck.nim"

task winFlags, "Print the Windows x64 cross-compile flags, one per line":
  for flag in winX64Flags(): echo flag

proc buildProbe(dll: string; defines = "") =
  ## One DLL from examples/probe/probe.nim, with a cache of its own.
  let cache = thisDir() / ".nimcache" / "probe" / dll.changeFileExt("")
  var cmd = "c"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " -d:dll " & defines & " --passC:'-include tools/nimmain.h' " &
    "--nimcache:" & quoteShell(cache) & " -o:examples/probe/" & dll &
    " examples/probe/probe.nim"

proc buildProbes() =
  let temp = thisDir() / ".scratch" / "tmp"
  exec "mkdir -p " & quoteShell(temp)
  putEnv("TMPDIR", temp)
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  if getEnv("XDG_CACHE_HOME").len == 0:
    putEnv("XDG_CACHE_HOME", thisDir() / ".nimcache")
  buildProbe("NimProbe.dll")
  # 4096-byte alignment puts probePing at a different RVA than NimProbe.dll.
  buildProbe("NimProbeNext.dll", "-d:probeNext --passC:-falign-functions=4096")

task probeDll, "Cross-compile the two Excel probe DLLs into examples/probe/":
  buildProbes()

task probeKit, "Build the probe DLLs, zip the Excel kit into dist/ and check the zip":
  buildProbes()
  exec "python3 examples/probe/make_kit.py"
  # guard: kit-check. The zip is checked after it is written, so a changed module fails the task.
  exec "python3 examples/probe/check_kit.py"

proc runTests(taskName: string; extraCompilerArgs = "") =
  ## Build the runner with private artifacts and forward the task arguments. `all` as the
  ## first argument stands for "no test name": runner options follow it.
  for name in ["all", "tall"]:
    for folder in ["tests", "tests/windows"]:
      let file = folder / name & ".nim"
      if fileExists(thisDir() / file):
        quit "nim " & taskName & ": `all` is a reserved word of this task; rename " & file, 2

  var compilerArgs: string
  var args: seq[string]
  var seen = false
  for i in 1 .. paramCount():
    let arg = paramStr(i)
    if seen: args.add arg
    elif cmpIgnoreStyle(arg, taskName) == 0: seen = true
    else: compilerArgs.add " " & quoteShell(arg)

  if args.len > 0 and args[0] == "all":
    args.delete(0)
    for arg in args:
      if not arg.startsWith("-"):
        quit "nim " & taskName & ": only options follow `all`; to pick tests leave it out: nim " &
          taskName & " " & quoteShell(arg), 2
  elif args.len > 0 and args[0].startsWith("-"):
    var line = "nim " & taskName & " all"
    for arg in args:
      if arg notin ["-", "--"]: line.add " " & quoteShell(arg)
    quit "nim " & taskName & ": options without a test name follow `all`: " & line, 2

  var testArgs: string
  for arg in args:
    if arg != "--": testArgs.add " " & quoteShell(arg)

  # Reserve a directory before building the runner so simultaneous tasks cannot share it.
  let makeTempDir =
    when hostOS == "windows":
      "powershell -NoProfile -NonInteractive -Command " & quoteShell(
        "$p = Join-Path ([IO.Path]::GetTempPath()) ('nimvba-tester-' + [guid]::NewGuid()); " &
        "(New-Item -ItemType Directory -Path $p -ErrorAction Stop).FullName")
    else:
      "mktemp -d " & quoteShell(absolutePath(getTempDir()) / "nimvba-tester-XXXXXXXX")
  let (output, code) = gorgeEx(makeTempDir)
  if code != 0:
    raise newException(OSError, "could not create a temporary test runner directory: " & output)
  let privateDir = output.strip
  defer: rmDir(privateDir)
  selfExec "c -r --hints:off --warnings:off" & compilerArgs & extraCompilerArgs &
    " --nimcache:" & quoteShell(privateDir / "cache") &
    " -o:" & quoteShell(privateDir / toExe("tester")) & " tests/tester.nim" &
    testArgs

task test, "Run the test suite (tests/t*.nim, in parallel; names narrow it, or all <options>)":
  runTests("test")

task asan, "Run the tests under AddressSanitizer (clang; names narrow it, or all <options>)":
  let flags = "--cc:clang -d:useMalloc -d:noSignalHandler --debugger:native " &
    "--passC:-fsanitize=address --passC:-fno-omit-frame-pointer --passL:-fsanitize=address"
  runTests("asan", " " & quoteShell("-d:testerRequiredFlags=" & flags))

task fmt, "Format every Nim file with nimpretty":
  exec "find src tests tools -name '*.nim' -exec nimpretty --indent:2 --maxLineLen:100 {} +"

task docs, "HTML documentation into htmldocs/":
  selfExec "doc --outdir:htmldocs " & main
  # The pages `main` links to for what it re-exports, and marshal.nim, which can be
  # imported on its own. Documented as on Windows, the platform they are built for.
  for module in ["src/nimvba/cell.nim", "src/nimvba/exports.nim", "src/nimvba/marshal.nim"]:
    selfExec "doc --os:windows --outdir:htmldocs " & module

task depsStatus, "Each locked dependency: locked vs checked-out commit, mounts, local changes":
  selfExec "r --hints:off --warnings:off tools/deps.nim status"

task depsSync, "Check out each managed dependency at its locked commit":
  selfExec "r --hints:off --warnings:off tools/deps.nim sync"

task depsCheck, "Check locked configuration and the existence of compiler paths":
  selfExec "r --hints:off --warnings:off tools/deps.nim check"
