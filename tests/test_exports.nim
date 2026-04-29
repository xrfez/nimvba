## test_exports.nim — verify the vbaExport macro and VBA declaration building.

import std/unittest
import std/strutils
import nimvba/types
import nimvba/registry
import nimvba/exports

# ---------------------------------------------------------------------------
# Compile-time check: these procs must compile with correct pragmas.
# If the macro is broken this file won't compile.
# ---------------------------------------------------------------------------

setVbaDllName("test.dll")

proc nimAdd*(a, b: int32): int32 {.vbaExport.} = a + b
proc nimScale*(v: float64, f: float64): float64 {.vbaExport.} = v * f
proc nimGreeting*(buf: cstring): void {.vbaExport.} = discard buf
# func keyword must also be accepted by the macro
func nimSquare*(x: int32): int32 {.vbaExport.} = x * x

# ---------------------------------------------------------------------------
# Compile-time assertions on the registry (must use static:)
# ---------------------------------------------------------------------------

static:
  assert readVbaDecls().len >= 3, "expected at least 3 registered declarations"
  var foundAdd = false
  for d in readVbaDecls():
    if "nimAdd" in d: foundAdd = true
  assert foundAdd, "nimAdd should be in registry"

# ---------------------------------------------------------------------------
# Runtime tests — buildVbaDecl is a pure function, testable at runtime
# ---------------------------------------------------------------------------

suite "buildVbaDecl":

  test "void return produces Sub":
    let params = @[VbaParam(name: "x", vbaType: vtkLong, passBy: pbByVal)]
    let decl = buildVbaDecl("myProc", params, vtkVoid, "foo.dll")
    check decl.startsWith("Public Declare PtrSafe Sub")
    check "myProc"  in decl
    check "foo.dll" in decl

  test "non-void return produces Function":
    let params: seq[VbaParam] = @[]
    let decl = buildVbaDecl("getVal", params, vtkDouble, "foo.dll")
    check "Function" in decl
    check "Double"   in decl

  test "single param is inline without line continuation":
    let params = @[VbaParam(name: "n", vbaType: vtkLong, passBy: pbByVal)]
    let decl = buildVbaDecl("f", params, vtkVoid, "x.dll")
    check "(ByVal n As Long)" in decl
    check decl.count(" _\n") == 1  # only the Lib line break, not extra param break

  test "two params use line continuation":
    let params = @[
      VbaParam(name: "a", vbaType: vtkLong,   passBy: pbByVal),
      VbaParam(name: "b", vbaType: vtkDouble, passBy: pbByVal),
    ]
    let decl = buildVbaDecl("g", params, vtkVoid, "x.dll")
    check " _\n" in decl

  test "empty param list produces ()":
    let decl = buildVbaDecl("init", @[], vtkVoid, "x.dll")
    check "()" in decl

  test "ByRef for pointer types":
    let params = @[VbaParam(name: "p", vbaType: vtkLongPtr, passBy: pbByRef)]
    let decl = buildVbaDecl("takePtr", params, vtkVoid, "x.dll")
    check "ByRef" in decl

  test "ByVal for scalar types":
    let params = @[VbaParam(name: "v", vbaType: vtkDouble, passBy: pbByVal)]
    let decl = buildVbaDecl("takeDouble", params, vtkDouble, "x.dll")
    check "ByVal v As Double" in decl

suite "vbaExport macro":

  test "macro-generated procs are callable at runtime":
    check nimAdd(2, 3) == 5
    check nimScale(2.0, 3.5) == 7.0

  test "func keyword is accepted and callable":
    check nimSquare(7) == 49
