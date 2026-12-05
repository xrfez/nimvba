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

const
  main = "src/nimvba.nim"
  zigcc = "tools/zigcc"
  zig = " --cc:clang --clang.exe:" & zigcc & " --clang.linkerexe:" & zigcc & " "

task winRelease, "Cross-compile the basic example as a Windows x64 DLL with Zig":
  let temp = getTempDir()
  putEnv("TEMP", temp)
  putEnv("TMP", temp)
  selfExec "c" & zig & "--os:windows --cpu:amd64 -d:dll " &
    "--passC:'-include tools/nimmain.h' --passC:'-target x86_64-windows-gnu' " &
    "--passL:'-target x86_64-windows-gnu' -o:bin/NimBasic.dll examples/basic/basic.nim"

task test, "Run the test suite (tests/t*.nim, in parallel; names narrow it)":
  var compilerArgs, testArgs: string
  var seen = false
  for i in 1 .. paramCount():
    if seen:
      if paramStr(i) != "--":
        testArgs.add " " & quoteShell(paramStr(i))
    elif cmpIgnoreStyle(paramStr(i), "test") == 0: seen = true
    else: compilerArgs.add " " & quoteShell(paramStr(i))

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
  selfExec "c -r --hints:off --warnings:off" & compilerArgs &
    " --nimcache:" & quoteShell(privateDir / "cache") &
    " -o:" & quoteShell(privateDir / toExe("tester")) & " tests/tester.nim" & testArgs

task asan, "Run the tests under AddressSanitizer (clang)":
  selfExec "c -r --hints:off --warnings:off tests/tester.nim " &
    "--flags:'--cc:clang -d:useMalloc -d:noSignalHandler --debugger:native " &
    "--passC:-fsanitize=address --passC:-fno-omit-frame-pointer --passL:-fsanitize=address'"

task fmt, "Format every Nim file with nimpretty":
  exec "find src tests tools -name '*.nim' -exec nimpretty --indent:2 --maxLineLen:100 {} +"

task docs, "HTML documentation into htmldocs/":
  selfExec "doc --project --outdir:htmldocs " & main

task depsStatus, "Each locked dependency: locked vs checked-out commit, mounts, local changes":
  selfExec "r --hints:off --warnings:off tools/deps.nim status"

task depsSync, "Check out each managed dependency at its locked commit":
  selfExec "r --hints:off --warnings:off tools/deps.nim sync"

task depsCheck, "Check locked configuration and the existence of compiler paths":
  selfExec "r --hints:off --warnings:off tools/deps.nim check"
