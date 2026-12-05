## Restoring checkout-relative output leaves the expected temporary .bas file missing.

import std/[math, os, strutils]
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

# Compile and read the module in the temporary directory assigned to this test.
const basPath = getTempDir() / "out_codegen_test.bas"
generateVbaModule(basPath, dllName = "codegen_test.dll")

# ---------------------------------------------------------------------------
# Runtime tests — read back the written file and check its contents.
# ---------------------------------------------------------------------------

let basContent = readFile(basPath)

block output_file_exists:
  doAssert fileExists(getTempDir() / "out_codegen_test.bas")

block file_contains_option_explicit:
  doAssert "Option Explicit" in basContent

block nimvbaInit_sub_is_present:
  doAssert "nimvbaInit" in basContent

block nimvbaDeinit_sub_is_present:
  doAssert "nimvbaDeinit" in basContent

block nimPow_appears_as_function_returning_long:
  doAssert "nimPow" in basContent
  doAssert "Function" in basContent
  doAssert "Long" in basContent

block nimSqrt_appears_as_function_returning_double:
  doAssert "nimSqrt" in basContent
  doAssert "Double" in basContent

block dll_name_is_embedded:
  doAssert "codegen_test.dll" in basContent
