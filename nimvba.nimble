# Package
version       = "0.1.0"
author        = "nimvba contributors"
description   = "Bridge VBA/Excel to Nim via a compiled DLL. Write idiomatic Nim, call it from Excel."
license       = "MIT"
srcDir        = "src"

# Dependencies
requires "nim >= 2.0.0"
requires "winim >= 3.9.0"

# Tasks
task test, "Run the test suite":
  exec "nim c -r --path:src tests/test_types.nim"
  exec "nim c -r --path:src tests/test_exports.nim"
  exec "nim c -r --path:src tests/test_codegen.nim"

task example_basic, "Compile basic example as a DLL (requires Windows for full test)":
  exec "nim c --app:lib --noMain --gc:orc -d:release -o:examples/basic/nimbasic.dll examples/basic/basic.nim"

task example_arrays, "Compile arrays example as a DLL":
  exec "nim c --app:lib --noMain --gc:orc -d:release -o:examples/arrays/nimarrays.dll examples/arrays/arrays.nim"
