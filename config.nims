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
  ## linker. The one definition: `winRelease` and `winCheck` use it, and the test runner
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

proc taskArgs(taskName: string): seq[string] =
  ## The command line arguments after `taskName`.
  var seen = false
  for i in 1 .. paramCount():
    if seen: result.add paramStr(i)
    elif cmpIgnoreStyle(paramStr(i), taskName) == 0: seen = true

proc gitLine(args: string): string =
  let (output, code) = gorgeEx("git -c core.quotepath=off " & args)
  if code != 0:
    quit "git " & args & " failed: " & output, 1
  output.strip

proc buildKitDll(dir, name, source: string; flags = "") =
  ## `<dir>/<name>.dll` from `source` for Windows x64 as `winRelease` builds, with the
  ## `.bas` and `.json` the build writes beside it.
  var cmd = "c --hints:off --warnings:off"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " --app:lib -d:release " & flags & " --nimcache:" &
    quoteShell(dir / "cache" / name) & " -o:" & quoteShell(dir / name & ".dll") & " " &
    quoteShell(thisDir() / source)

task acceptanceKit, "Build the Excel acceptance kit into dist/ (or NIMVBA_KIT_OUT) and check it":
  # No folder argument: nim reads a trailing path as the project and never runs this task.
  let args = taskArgs("acceptanceKit")
  if args.len > 0:
    quit "nim acceptanceKit: give no argument; set NIMVBA_KIT_OUT to the output folder, not " &
      args.join(" "), 2
  let kitOut = getEnv("NIMVBA_KIT_OUT", "dist")
  if kitOut.len == 0:
    quit "nim acceptanceKit: NIMVBA_KIT_OUT is empty", 2
  let output = if isAbsolute(kitOut): kitOut else: thisDir() / kitOut
  let python = when defined(windows): "python" else: "python3"
  let zipkit = thisDir() / "examples" / "acceptance" / "zipkit.py"
  # A changed workbook is refused before any directory is made or any DLL is built.
  let (kept, keptCode) = gorgeEx(python & " -B " & quoteShell(zipkit) & " --keep-returned " &
    quoteShell(output))
  # guard: returned-quit. The task stops here: one line, no trace, nothing written.
  if keptCode != 0:
    quit(kept.strip, keptCode)
  let build = output / "build"
  let temp = build / "tmp"
  mkDir(temp)
  putEnv("TMPDIR", temp)
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  var commit = gitLine("rev-parse HEAD")
  if gitLine("status --porcelain --untracked-files=no").len > 0:
    commit.add "+changes"
  # Accept's `kit` names its build time: the commit's time, so a second build is the same.
  putEnv("SOURCE_DATE_EPOCH", gitLine("log -1 --format=%ct HEAD"))
  let acceptFlags = "--noMain " & quoteShell("-d:acceptCommit=" & commit)
  buildKitDll(build, "MyLib", "examples/mylib/mylib.nim")
  buildKitDll(build, "Accept", "examples/acceptance/accept.nim", acceptFlags)
  buildKitDll(build, "AcceptNext", "examples/acceptance/accept.nim",
    acceptFlags & " -d:acceptNext")
  for name in ["Gone", "Bits", "Stale"]:
    buildKitDll(build, name, "examples/acceptance/side.nim", "--noMain")
  # Stale.bas names the newer `ping`, which Stale.dll lacks.
  buildKitDll(build / "sidenew", "Stale", "examples/acceptance/side.nim", "--noMain -d:sideNew")
  # Bits.bas stays from side.nim; Bits.dll becomes a 32-bit library.
  exec quoteShell(thisDir() / "tools" / "zigcc") & " -target x86-windows-gnu -shared -o " &
    quoteShell(build / "Bits.dll") & " " & quoteShell(thisDir() / "examples/acceptance/bits32.c")
  selfExec "c -r --hints:off --warnings:off --nimcache:" & quoteShell(build / "cache" / "kit") &
    " -o:" & quoteShell(build / "kit".toExe) & " " &
    quoteShell(thisDir() / "examples/acceptance/kit.nim") & " " &
    quoteShell(build / "Acceptance.bas")
  # guard: kit-check. zipkit.py reopens the zip and the workbook it wrote and fails the task
  # on any difference from the build.
  exec python & " -B " & quoteShell(zipkit) & " " &
    quoteShell(build) & " " & quoteShell(output) & " " & quoteShell(commit)

task acceptanceRead, "Print a returned workbook's result table (--work: the second sheet)":
  var cmd = (when defined(windows): "python" else: "python3") & " -B " &
    quoteShell(thisDir() / "examples/acceptance/results.py")
  for arg in taskArgs("acceptanceRead"):
    # gorgeEx runs in this file's folder: a workbook path is made absolute here.
    let path = if arg.startsWith("-") or isAbsolute(arg): arg else: getCurrentDir() / arg
    cmd.add " " & quoteShell(path)
  let (output, code) = gorgeEx(cmd)
  echo output
  # The exit status is the reader's: 0 only when every row reads ok or fact.
  quit code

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

task docs, "HTML documentation into htmldocs/, with its index; fails on a dead relative link":
  const outDir = "htmldocs"
  # A page left by an earlier run would hide a link to a page this run no longer writes.
  if dirExists(outDir): rmDir(outDir)
  let doc = "doc --index:on --outdir:" & outDir & " "
  selfExec doc & main
  # Every module of the library: a page links to each module it imports. All but `main` are
  # documented as on Windows, the platform they are built for.
  for module in listFiles("src/nimvba"):
    if module.endsWith(".nim"): selfExec doc & "--os:windows " & module
  # `nim doc` indexes an enum value as `page.html#value` and writes no such anchor: point the
  # entry at the enum. A line is: kind, name, link, `Enum.value`, ...
  for file in listFiles(outDir):
    if file.endsWith(".idx"):
      var lines = readFile(file).split('\n')
      for line in lines.mitems:
        var fields = line.split('\t')
        if fields.len > 3 and fields[3].endsWith("." & fields[1]):
          let enumName = fields[3][0 ..< fields[3].len - fields[1].len - 1]
          fields[2] = fields[2].split('#')[0] & "#" & enumName
          line = fields.join("\t")
      writeFile(file, lines.join("\n"))
  # theindex.html, which every page links to.
  selfExec "buildIndex -o:" & outDir & "/theindex.html " & outDir
  selfExec "r --hints:off --warnings:off tools/doclinks.nim " & outDir

task depsStatus, "Each locked dependency: locked vs checked-out commit, mounts, local changes":
  selfExec "r --hints:off --warnings:off tools/deps.nim status"

task depsSync, "Check out each managed dependency at its locked commit":
  selfExec "r --hints:off --warnings:off tools/deps.nim sync"

task depsCheck, "Check locked configuration and the existence of compiler paths":
  selfExec "r --hints:off --warnings:off tools/deps.nim check"
