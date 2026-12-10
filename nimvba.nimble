import std/strutils

# Package
version       = "0.2.0"
author        = "nimvba contributors"
description   = "Bridge VBA/Excel to Nim via a compiled DLL. Write idiomatic Nim, call it from Excel."
license       = "MIT"
srcDir        = "src"

# Dependencies
requires "nim >= 2.0.0"
requires "winim >= 3.9.0"

# Tasks
task test, "Run the whole test suite; takes no arguments":
  # Nimble puts its own flags before the task word, so only words after it are the user's.
  for i in 0 ..< paramCount():
    if cmpIgnoreStyle(paramStr(i), "test") == 0:
      quit "nimble test takes no arguments: give test names and options to `nim test`", 1
  selfExec "--hints:off test"

task example_basic, "Compile basic example as a DLL (requires Windows for full test)":
  exec "nim c --app:lib --noMain --gc:orc -d:release -o:examples/basic/nimbasic.dll examples/basic/basic.nim"

task example_arrays, "Compile arrays example as a DLL":
  exec "nim c --app:lib --noMain --gc:orc -d:release -o:examples/arrays/nimarrays.dll examples/arrays/arrays.nim"
