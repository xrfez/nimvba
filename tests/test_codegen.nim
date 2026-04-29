import std/math
## test_codegen.nim — verify generateVbaModule writes correct .bas content.

import std/unittest
import std/os
import std/strutils
import nimvba/registry
import nimvba/exports
import nimvba/codegen

# Set a fresh DLL name so these tests are independent of test_exports state.
setVbaDllName("codegen_test.dll")

proc nimPow*(base, exp: int32): int32 {.vbaExport.} =
  var r = 1'i32
  for _ in 1 .. exp:
    r *= base
  r

proc nimSqrt*(x: float64): float64 {.vbaExport.} =
  sqrt(x)

# Write the module to a temp file during compilation.
generateVbaModule("tests/out_codegen_test.bas", dllName = "codegen_test.dll")

# ---------------------------------------------------------------------------
# Runtime tests — read back the written file and check its contents.
# ---------------------------------------------------------------------------

suite "generateVbaModule output":
  test "output file exists":
    check fileExists("tests/out_codegen_test.bas")

  test "file contains Option Explicit":
    let content = readFile("tests/out_codegen_test.bas")
    check "Option Explicit" in content

  test "nimvbaInit Sub is present":
    let content = readFile("tests/out_codegen_test.bas")
    check "nimvbaInit" in content

  test "nimPow appears as Function returning Long":
    let content = readFile("tests/out_codegen_test.bas")
    check "nimPow" in content
    check "Function" in content
    check "Long" in content

  test "nimSqrt appears as Function returning Double":
    let content = readFile("tests/out_codegen_test.bas")
    check "nimSqrt" in content
    check "Double" in content

  test "DLL name is embedded":
    let content = readFile("tests/out_codegen_test.bas")
    check "codegen_test.dll" in content
