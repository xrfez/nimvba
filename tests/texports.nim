## texports.nim — verify the vbaExport macro, its compile-time list and VBA declarations.
## Saw fail first: with the temp-file channel, `vbaExports` did not exist, a compile saw the
## declarations of an earlier compile in the same temporary directory (`separateCompiles`),
## and a Windows-target check without TEMP failed to open `/tmp\nimvba_decls.tmp`
## (`crossCheckWritesNothing`). Hashing only the name keeps the symbol when a type changes.
## Making `vbaExports` an argument-less compile-time proc folds it to the list as it was where
## `listedLater` is defined (1 entry). Filling every export's `form` as a function, or every
## `shape` as a scalar, fails the static assertions on them.

import std/[macros, os, osproc, strutils]
import nimvba/types
import nimvba/registry
import nimvba/exports
import sharedexport

macro listedLater(): untyped =
  # Defined before the exports below: the list must be read when the macro runs.
  newLit(vbaExports().len)

# ---------------------------------------------------------------------------
# Compile-time check: these procs must compile with correct pragmas.
# If the macro is broken this file won't compile.
# ---------------------------------------------------------------------------

setVbaDllName("test.dll")

proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  ## Adds two whole numbers.
  a + b

type Num = int32

proc nimNum*(a: Num): Num {.vbaExport.} =
  a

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
  doAssert listedLater() == 6, "a macro defined earlier reads the whole list"
  let list = vbaExports()
  var names: seq[string]
  for e in list:
    names.add e.name
  doAssert names == @["nimTwice", "nimAdd", "nimNum", "nimScale", "nimGreeting", "nimSquare"],
    $names
  let add = list[1]
  doAssert add.doc == "Adds two whole numbers.", add.doc
  doAssert add.symbol == symbolFor(add) and add.symbol.startsWith("nimAdd_")
  doAssert add.symbol.len == "nimAdd_".len + 8
  doAssert add.params.len == 2 and add.params[1].name == "b"
  doAssert add.params[0].nimType == "int32" and add.params[0].kind == etInt32
  doAssert vbaType(add.params[0].kind) == "Long"
  doAssert add.hasResult and add.resultKind == etInt32 and add.resultNimType == "int32"
  doAssert list[0].doc == "Doubles a number.", "an export from another module"
  let num = list[2]
  doAssert num.doc == ""
  doAssert num.params[0].nimType == "Num" and num.params[0].kind == etInt32
  doAssert num.resultNimType == "Num" and num.resultKind == etInt32
  let greeting = list[4]
  doAssert not greeting.hasResult and greeting.params[0].kind == etString
  doAssert add.form == efFunction and greeting.form == efSub
  doAssert add.params[0].shape == vsScalar and add.resultShape == vsScalar
  doAssert greeting.params[0].shape == vsText
  doAssert not add.params[0].writeBack and add.params[0].default == ""
  doAssert vbaType(greeting.params[0].kind) == "String"
  doAssert readVbaDecls().len == list.len, "one declaration per export, nothing else"
  doAssert ("Alias \"" & add.symbol & "\"") in readVbaDecls()[1]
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

block symbol_follows_the_resolved_signature:
  let base = ExportInfo(name: "f", params: @[ExportParam(name: "a", kind: etInt32)],
    hasResult: true, resultKind: etInt32)
  doAssert signature(base) == "f(a: int32): int32"
  var retyped = base
  retyped.params[0].kind = etInt64
  var renamed = base
  renamed.params[0].name = "b"
  var noResult = base
  noResult.hasResult = false
  var aliased = base
  aliased.params[0].nimType = "Num"
  doAssert symbolFor(retyped) != symbolFor(base)
  doAssert symbolFor(renamed) != symbolFor(base)
  doAssert symbolFor(noResult) != symbolFor(base)
  doAssert symbolFor(aliased) == symbolFor(base), "an alias of the same type keeps the symbol"
  doAssert symbolFor(base) == "f_" & symbolFor(base)[2 .. ^1].toLowerAscii

proc nimCheck(dir, file: string; flags = ""): (string, int) =
  ## Compiles to C without linking: `nim check` skips compile-time file writes.
  let root = currentSourcePath().parentDir.parentDir
  execCmdEx(quoteShell(getCurrentCompilerExe()) & " c --compileOnly --skipParentCfg --hints:off --warnings:off " &
    flags & " --path:" & quoteShell(root / "src") & " --path:" &
    quoteShell(root / "deps" / "winim") & " --nimcache:" & quoteShell(dir / file & "-cache") &
    " " & quoteShell(dir / file & ".nim"))

block separateCompiles:
  # Two compiles in one temporary directory: the second sees only its own export.
  let dir = getTempDir() / "nimvba-texports-" & $getCurrentProcessId()
  createDir(dir)
  writeFile(dir / "first.nim", "import nimvba/exports\nproc first(a: int32) {.vbaExport.} = discard\n")
  writeFile(dir / "second.nim", """
import nimvba/[exports, registry]
proc second(a: int32) {.vbaExport.} = discard
static:
  doAssert readVbaDecls().len == 1, $readVbaDecls()
""")
  let (o1, c1) = nimCheck(dir, "first")
  doAssert c1 == 0, o1
  let (o2, c2) = nimCheck(dir, "second")
  doAssert c2 == 0, "the second compile saw the first's declarations:\n" & o2
  removeDir(dir)

block crossCheckWritesNothing:
  # A Windows-target compile without TEMP or TMP: nothing is written while exports are
  # collected, so nothing can land outside a writable folder.
  let dir = getTempDir() / "nimvba-texports-cross-" & $getCurrentProcessId()
  createDir(dir)
  writeFile(dir / "cross.nim", "import nimvba/exports\nproc cross(a: int32) {.vbaExport.} = discard\n")
  let saved = (getEnv("TEMP"), getEnv("TMP"))
  delEnv("TEMP")
  delEnv("TMP")
  let (output, code) = nimCheck(dir, "cross", "--os:windows --cpu:amd64")
  putEnv("TEMP", saved[0])
  putEnv("TMP", saved[1])
  doAssert code == 0, output
  removeDir(dir)

block macro_generated_procs_are_callable:
  doAssert nimAdd(2, 3) == 5
  doAssert nimScale(2.0, 3.5) == 7.0

block func_keyword_is_accepted:
  doAssert nimSquare(7) == 49
