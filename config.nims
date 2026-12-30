# Library configuration and development tasks. Run tasks as `nim <task>`.

import std/[hashes, os, strutils]
from system {.all.} import rawExec
import "tools/zigcommand"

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
  ## `winX64Flags` of `tools/zigcommand.nim` for this host. `winRelease`, `winCheck` and the
  ## kit's x64 DLLs use it, and the test runner reads it through `nim winFlags` for files
  ## marked `## Under Wine`.
  winX64Flags(thisDir(), hostOS == "windows")

task winRelease, "Build the mylib example as a Windows x64 DLL (Zig cross-compile off Windows)":
  let temp = getTempDir()
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  var cmd = "c"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim"

task winCheck, "Build the DLL checker as bin/nimvbacheck.exe (Zig cross-compile off Windows)":
  let temp = getTempDir()
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  var cmd = "c"
  for flag in winX64Flags(): cmd.add " " & quoteShell(flag)
  selfExec cmd & " -d:release -o:bin/nimvbacheck.exe tools/nimvbacheck.nim"

task winFlags, "Print the compiler flags of the Windows x64 builds on this host, one per line":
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
  exec zigCc(thisDir(), hostOS == "windows") & " -target x86-windows-gnu -shared -o " &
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
  # Decode UTF-8 workbook arguments at Python startup, even under an ASCII locale.
  var cmd = (when defined(windows): "python" else: "python3") & " -X utf8 -B " &
    quoteShell(thisDir() / "examples/acceptance/results.py")
  for arg in taskArgs("acceptanceRead"):
    # gorgeEx runs in this file's folder: a workbook path is made absolute here.
    let path = if arg.startsWith("-") or isAbsolute(arg): arg else: getCurrentDir() / arg
    cmd.add " " & quoteShell(path)
  let (output, code) = gorgeEx(cmd)
  echo output
  # The exit status is the reader's: 0 only when every row reads ok or fact.
  quit code

proc kitHostNames(): seq[string] =
  ## Kit hosts are every `VbaHost` except excel and the reserved host. The enum is read
  ## here, not imported: a copied `config.nims` must still load where `hosts.nim` is absent.
  let path = thisDir() / "src" / "nimvba" / "hosts.nim"
  let text = readFile(path)
  let marker = "VbaHost* = enum"
  let start = text.find(marker)
  if start < 0:
    quit "nim hostcheckKit: " & marker & " is missing from " & path, 2
  let body = text[start ..< text.find("\n\n", start)]
  for line in body.splitLines:
    let eq = line.find(" = \"")
    if eq >= 0:
      let close = line.find('"', eq + 4)
      if close >= 0:
        let name = line[eq + 4 ..< close]
        if name notin ["excel", "other"]:
          result.add name
  if result.len == 0:
    quit "nim hostcheckKit: no kit hosts in " & path, 2

task hostcheckKit, "Build a VBA host check kit into dist/<host>":
  let args = taskArgs("hostcheckKit")
  let names = kitHostNames()
  if args.len != 1 or args[0] notin names:
    quit "usage: nim hostcheckKit " & names.join("|"), 2
  let host = args[0]
  let kitOut = getEnv("NIMVBA_KIT_OUT", "dist")
  if kitOut.len == 0:
    quit "nim hostcheckKit: NIMVBA_KIT_OUT is empty", 2
  let output = if isAbsolute(kitOut): kitOut else: thisDir() / kitOut
  let source = thisDir() / "examples" / "hostcheck"
  let build = thisDir() / ".nimcache" / "hostcheck" / $hash(output) / host
  let temp = build / "tmp"
  mkDir(temp)
  putEnv("TMPDIR", temp)
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  buildKitDll(build, "HostCheck", "examples/hostcheck/hostcheck.nim", "-d:nimvbaHost=" & host)
  let runner = readFile(source / "runner.bas").replace("\r\n", "\n").replace("\n", "\r\n")
  let moduleText = readFile(build / "HostCheck.bas") & "\r\n" & runner
  let dest = output / host
  mkDir(dest)
  cpFile(build / "HostCheck.dll", dest / "HostCheck.dll")
  writeFile(dest / "HostCheck.bas", moduleText)
  let readme = if host == "word": "README.txt" else: "README." & host & ".txt"
  cpFile(source / readme, dest / "README.txt")

task hostcheckRead, "Print a returned VBA host check report":
  let python = when hostOS == "windows": "python" else: "python3"
  var cmd = python & " -X utf8 -B " &
    quoteShell(thisDir() / "examples" / "hostcheck" / "results.py")
  # `nim hostcheckRead -- <file>`: after `--` Nim takes no project file, so a report outside
  # this folder does not move the project folder (and the task) away from here.
  for arg in taskArgs("hostcheckRead"):
    if arg != "--":
      let path = if isAbsolute(arg): arg else: getCurrentDir() / arg
      cmd.add " " & quoteShell(path)
  hint("QuitCalled", false)
  quit rawExec(cmd)

proc runTests(taskName: string; extraCompilerArgs = ""): int =
  ## Build and run from the checkout root with private artifacts. The runner selects
  ## test files by basename, regardless of the caller's directory. `all` as the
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
    var names, options: string
    for arg in args:
      if arg notin ["-", "--", "all"]:
        if arg.startsWith("-"):
          options.add " " & quoteShell(arg)
        else:
          names.add " " & quoteShell(arg)
    let selection = if names.len == 0: " all" else: names
    let line = "nim " & taskName & selection & options
    let reason =
      if names.len == 0: "options without a test name follow `all`: "
      else: "options follow the test names: "
    quit "nim " & taskName & ": " & reason & line, 2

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
  let runner = quoteShell(privateDir / toExe("tester"))
  cd thisDir()
  selfExec "c --hints:off --warnings:off" & compilerArgs & extraCompilerArgs &
    " --nimcache:" & quoteShell(privateDir / "cache") &
    " -o:" & runner & " tests/tester.nim"
  # Use the NimScript primitive behind selfExec to stream output and keep the runner's status.
  when hostOS == "linux":
    # Field 22 follows the parenthesized command, which can contain spaces and ')'.
    let stat = readFile("/proc/self/stat")
    let owner = stat.substr(0, stat.find(' ') - 1) & ":" &
      stat.substr(stat.rfind(')') + 2).splitWhitespace()[19]
    # The waiting shell removes the private runner if Nim cannot run its defer. A group
    # signal would also kill that shell, so it traps TERM, INT and HUP and still removes it.
    # A name of its own, unset then assigned without export, so an inherited `dir`
    # reaches the tests and a caller-exported copy of this name does not.
    let testerDir = quoteShell(privateDir)
    result = rawExec("unset nimvba_tester_dir; nimvba_tester_dir=" & testerDir &
      "; cleanup() { s=$?; trap '' TERM INT HUP; " &
      "rm -r -- \"${nimvba_tester_dir:?}\"; exit $s; }; " &
      "trap cleanup TERM INT HUP; " &
      "NIMVBA_TEST_OWNER=" & quoteShell(owner) & " " & runner & testArgs & "; cleanup")
  else:
    result = rawExec(runner & testArgs)

task test, "Run the test suite (tests/t*.nim, in parallel; names narrow it, or all <options>)":
  hint("QuitCalled", false)
  quit runTests("test")

task asan, "Run the tests under AddressSanitizer (clang; names narrow it, or all <options>)":
  let flags = "--cc:clang -d:useMalloc -d:noSignalHandler --debugger:native " &
    "--passC:-fsanitize=address --passC:-fno-omit-frame-pointer --passL:-fsanitize=address"
  hint("QuitCalled", false)
  quit runTests("asan", " " & quoteShell("-d:testerRequiredFlags=" & flags))

task fmt, "Format every Nim file with nph":
  exec "nph src tests tools examples"

task apidoc, "Write the Nim API reference to docs/api.md":
  selfExec "r --hints:off --warnings:off " &
    quoteShell(thisDir() / "tools" / "apidoc.nim")

proc docsOutKind(path: string): string =
  ## "absent", "dir", "symlink" or "other", without following a symlink.
  let cmd =
    when hostOS == "windows":
      let script = "$i = Get-Item -LiteralPath " & ("'" & path.replace("'", "''") & "'") &
        " -Force -ErrorAction SilentlyContinue; " &
        "if ($null -eq $i) { 'absent' } " &
        "elseif ($i.Attributes -band [IO.FileAttributes]::ReparsePoint) { 'symlink' } " &
        "elseif ($i.PSIsContainer) { 'dir' } else { 'other' }"
      "powershell -NoProfile -NonInteractive -Command " & quoteShell(script)
    else:
      "if [ -L " & quoteShell(path) & " ]; then echo symlink; " &
        "elif [ -d " & quoteShell(path) & " ]; then echo dir; " &
        "elif [ -e " & quoteShell(path) & " ]; then echo other; " &
        "else echo absent; fi"
  gorgeEx(cmd).output.strip

proc refuseDocs(path, why: string) =
  ## One line naming `path`, then a non-zero exit. Deletes nothing.
  hint("QuitCalled", false)
  quit "nim docs: " & path & " " & why, 1

task docs, "Empty htmldocs/ beside config.nims, then write HTML docs; fails on a dead link":
  # Beside this file, not the working directory. A page left by an earlier run would hide
  # a link to a page this run no longer writes. A symlink is not followed.
  let outDir = thisDir() / "htmldocs"
  let root = thisDir()
  let kind = docsOutKind(outDir)
  if kind == "symlink":
    refuseDocs(outDir, "is a link or a placeholder, not a plain folder")
  elif kind != "absent" and kind != "dir":
    refuseDocs(outDir, "is not a folder")
  elif kind == "dir":
    rmDir(outDir)
  let doc = "doc --index:on --outdir:" & quoteShell(outDir) & " "
  selfExec doc & quoteShell(root / main)
  # Every module of the library: a page links to each module it imports. All but `main` are
  # documented as on Windows, the platform they are built for.
  for module in listFiles(root / "src" / "nimvba"):
    if module.endsWith(".nim"): selfExec doc & "--os:windows " & quoteShell(module)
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
  selfExec "buildIndex -o:" & quoteShell(outDir / "theindex.html") & " " & quoteShell(outDir)
  selfExec "r --hints:off --warnings:off " & quoteShell(root / "tools" / "doclinks.nim") &
    " " & quoteShell(outDir)

task depsStatus, "Each locked dependency: locked vs checked-out commit, mounts, local changes":
  selfExec "r --hints:off --warnings:off tools/deps.nim status"

task depsSync, "Check out each managed dependency at its locked commit":
  selfExec "r --hints:off --warnings:off tools/deps.nim sync"

task depsCheck, "Check locked configuration and the existence of Atlas dependency paths":
  selfExec "r --hints:off --warnings:off tools/deps.nim check"
