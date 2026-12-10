## texports.nim — verify the vbaExport macro and VBA declaration building.

import std/strutils
import nimvba/types
import nimvba/registry
import nimvba/exports

# ---------------------------------------------------------------------------
# Compile-time check: these procs must compile with correct pragmas.
# If the macro is broken this file won't compile.
# ---------------------------------------------------------------------------

setVbaDllName("test.dll")

proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  a + b

proc nimScale*(v: float64, f: float64): float64 {.vbaExport.} =
  v * f

proc nimGreeting*(name: string): void {.vbaExport.} =
  discard name

# func keyword must also be accepted by the macro
func nimSquare*(x: int32): int32 {.vbaExport.} =
  x * x

# ---------------------------------------------------------------------------
# Compile-time assertions on the registry
# ---------------------------------------------------------------------------

static:
  doAssert readVbaDecls().len >= 3, "expected at least 3 registered declarations"
  var foundAdd = false
  for d in readVbaDecls():
    if "nimAdd" in d:
      foundAdd = true
  doAssert foundAdd, "nimAdd should be in registry"
  # Text arrives as a pointer to the VBA string's UTF-16 data (StrPtr), never As String.
  var foundGreeting = false
  for d in readVbaDecls():
    if "nimGreeting" in d and "LongPtr" in d:
      foundGreeting = true
  doAssert foundGreeting, "string param should generate LongPtr in Declare"

# ---------------------------------------------------------------------------
# Runtime tests — buildVbaDecl is a pure function, testable at runtime
# ---------------------------------------------------------------------------

block void_return_produces_sub:
  let params = @[VbaParam(name: "x", vbaType: vtkLong, passBy: pbByVal)]
  let decl = buildVbaDecl("myProc", params, vtkVoid, "foo.dll")
  doAssert decl.startsWith("Public Declare PtrSafe Sub")
  doAssert "myProc" in decl
  doAssert "foo.dll" in decl

block non_void_return_produces_function:
  let decl = buildVbaDecl("getVal", @[], vtkDouble, "foo.dll")
  doAssert "Function" in decl
  doAssert "Double" in decl

block single_param_is_inline:
  let params = @[VbaParam(name: "n", vbaType: vtkLong, passBy: pbByVal)]
  let decl = buildVbaDecl("f", params, vtkVoid, "x.dll")
  doAssert "(ByVal n As Long)" in decl
  doAssert decl.count(" _\n") == 1 # only the Lib line-break, no extra param break

block two_params_use_line_continuation:
  let params = @[
    VbaParam(name: "a", vbaType: vtkLong, passBy: pbByVal),
    VbaParam(name: "b", vbaType: vtkDouble, passBy: pbByVal),
  ]
  doAssert " _\n" in buildVbaDecl("g", params, vtkVoid, "x.dll")

block empty_param_list_produces_parens:
  doAssert "()" in buildVbaDecl("init", @[], vtkVoid, "x.dll")

block byref_for_pointer_types:
  let params = @[VbaParam(name: "p", vbaType: vtkLongPtr, passBy: pbByRef)]
  doAssert "ByRef" in buildVbaDecl("takePtr", params, vtkVoid, "x.dll")

block byval_for_scalar_types:
  let params = @[VbaParam(name: "v", vbaType: vtkDouble, passBy: pbByVal)]
  doAssert "ByVal v As Double" in buildVbaDecl("takeDouble", params, vtkDouble, "x.dll")

block macro_generated_procs_are_callable:
  doAssert nimAdd(2, 3) == 5
  doAssert nimScale(2.0, 3.5) == 7.0

block func_keyword_is_accepted:
  doAssert nimSquare(7) == 49
