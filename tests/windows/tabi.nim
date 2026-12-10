## Under Wine: builds an x64 DLL of `{.vbaExport.}` procs and calls each stub through its C
## signature `int32 __stdcall <name>_<hash8>(<arguments>, VARIANT *result)`.
## Saw fail first: before the stub existed no `<name>_<hash8>` symbol was exported. Writing the
## Nim `bool` (1) instead of VT_BOOL's -1 fails `bools`; dropping the unpaired-surrogate or the
## odd-length check accepts that text; a lenient result conversion returns U+FFFD for
## `badText`; dropping the null `result` check crashes `nilResult`.
import std/[assertions, compilesettings, dynlib, os, strutils, unicode]
import winim/inc/[objbase, windef]
import nimvba/[registry, types]

proc parent(path: string): string =
  ## The directory of `path` with either separator: at compile time the os module uses the
  ## target's separator, not the host's.
  path[0 ..< max(path.rfind('/'), path.rfind('\\'))]

const
  root = currentSourcePath().parent.parent.parent
  outDir = querySetting(SingleValueSetting.outDir)
  crossBuild = "--os:windows" in querySetting(SingleValueSetting.commandLine)

proc buildFixture(name, flags: string): string {.compileTime.} =
  ## Builds the fixture as `<outDir>/<name>.dll` and returns that path.
  let nim = quoteShell(getCurrentCompilerExe())
  let src = root & "/tests/windows/abifixture.nim"
  var cmd = nim & " c --hints:off --warnings:off --app:lib " & flags
  if crossBuild:
    let (lines, code) = gorgeEx("cd " & quoteShell(root) & " && " & nim & " --hints:off winFlags")
    doAssert code == 0, lines
    for flag in lines.splitLines:
      if flag.len > 0:
        cmd.add " " & quoteShell(flag)
  when defined(release) or defined(danger):
    cmd.add " -d:release"
  cmd.add " --path:" & quoteShell(root & "/src") & " --path:" & quoteShell(root & "/deps/winim") &
    " --nimcache:" & quoteShell(outDir & "/" & name & "-cache") &
    " -o:" & quoteShell(outDir & "/" & name & ".dll") & " " & quoteShell(src)
  let (output, code) = gorgeEx(cmd)
  doAssert code == 0, "fixture build failed:\n" & cmd & "\n" & output
  name & ".dll"

const
  mainDll = buildFixture("abifixture", "--noMain")
  retypedDll = buildFixture("abiretyped", "-d:retyped")

type
  Status = int32
  Out = ptr VARIANT

proc symbol(name: string; params: openArray[ExportType]; res: openArray[ExportType]): string =
  ## The symbol of `name(a, b, ...)` with the given resolved types (`res` empty: no result).
  var e = ExportInfo(name: name, hasResult: res.len > 0)
  for i, t in params:
    e.params.add ExportParam(name: $chr(ord('a') + i), kind: t)
  if res.len > 0:
    e.resultKind = res[0]
  symbolFor(e)

proc symbol1(name: string; t: ExportType): string =
  symbol(name, [t], [t])

proc load[T](lib: LibHandle; name: string): T =
  let p = lib.symAddr(name)
  doAssert p != nil, "the library exports " & name
  cast[T](p)

proc unitsOf(s: string): seq[uint16] =
  ## UTF-16 of `s`, independent of the library's converter.
  for r in s.runes:
    let cp = int(r)
    if cp >= 0x10000:
      result.add uint16(0xD800 + ((cp - 0x10000) shr 10))
      result.add uint16(0xDC00 + ((cp - 0x10000) and 0x3FF))
    else:
      result.add uint16(cp)

proc bstr(units: openArray[uint16]): BSTR =
  result = SysAllocStringLen(if units.len > 0: unsafeAddr units[0] else: nil, UINT(units.len))
  doAssert pointer(result) != nil

proc textUnits(v: VARIANT): seq[uint16] =
  doAssert v.vt == VT_BSTR, "a text result, got VARTYPE " & $v.vt
  let data = cast[ptr UncheckedArray[uint16]](v.bstrVal)
  for i in 0 ..< int(SysStringLen(v.bstrVal)):
    result.add data[i]

proc expectText(v: var VARIANT; expected: string; context: string) =
  let got = textUnits(v)
  doAssert got == unitsOf(expected), context & ": got " & $got & ", expected " & expected
  doAssert VariantClear(addr v) == 0

proc main() =
  let lib = loadLib(mainDll)
  doAssert lib != nil, "load " & mainDll
  var r: VARIANT

  block startsItself:
    # No NimMain or init call anywhere: the first stub call starts the runtime, once.
    let initCount = load[proc(r: Out): Status {.stdcall.}](lib,
        symbol("initCount", [], [etInt32]))
    doAssert initCount(addr r) == 0
    doAssert r.vt == VT_I4 and r.lVal == 1, "runtime started once, got " & $r.lVal

  block numbers:
    let echoI16 = load[proc(a: int16; r: Out): Status {.stdcall.}](lib,
        symbol1("echoI16", etInt16))
    for v in [low(int16), -1'i16, 0, high(int16)]:
      doAssert echoI16(v, addr r) == 0
      doAssert r.vt == VT_I2 and r.iVal == v, "int16 " & $v
    let echoI32 = load[proc(a: int32; r: Out): Status {.stdcall.}](lib,
        symbol1("echoI32", etInt32))
    for v in [low(int32), 7'i32, high(int32)]:
      doAssert echoI32(v, addr r) == 0
      doAssert r.vt == VT_I4 and r.lVal == v, "int32 " & $v
    for (name, t) in [("echoI64", etInt64), ("echoInt", etInt)]:
      let f = load[proc(a: int64; r: Out): Status {.stdcall.}](lib, symbol1(name, t))
      for v in [low(int64), -5'i64, high(int64)]:
        doAssert f(v, addr r) == 0
        doAssert r.vt == VT_I8 and r.llVal == v, name & " " & $v
    let echoU8 = load[proc(a: uint8; r: Out): Status {.stdcall.}](lib,
        symbol1("echoU8", etUInt8))
    for v in [0'u8, 200, 255]:
      doAssert echoU8(v, addr r) == 0
      doAssert r.vt == VT_UI1 and r.bVal == v, "uint8 " & $v
    let echoF32 = load[proc(a: float32; r: Out): Status {.stdcall.}](lib,
        symbol1("echoF32", etFloat32))
    doAssert echoF32(1.5'f32, addr r) == 0
    doAssert r.vt == VT_R4 and r.fltVal == 1.5'f32
    for (name, t) in [("echoF64", etFloat64), ("echoFloat", etFloat64)]:
      let f = load[proc(a: float64; r: Out): Status {.stdcall.}](lib, symbol1(name, t))
      for v in [-2.25e300, 0.1, 0.0]:
        doAssert f(v, addr r) == 0
        doAssert r.vt == VT_R8 and r.dblVal == v, name & " " & $v

  block bools:
    let echoBool = load[proc(a: int32; r: Out): Status {.stdcall.}](lib,
        symbol1("echoBool", etBool))
    let notBool = load[proc(a: int32; r: Out): Status {.stdcall.}](lib,
        symbol1("notBool", etBool))
    for (v, expected) in [(-1'i32, VARIANT_TRUE), (0'i32, VARIANT_FALSE), (1'i32, VARIANT_TRUE),
        (256'i32, VARIANT_TRUE)]:
      doAssert echoBool(v, addr r) == 0
      doAssert r.vt == VT_BOOL and r.boolVal == expected, "echoBool " & $v & ": " & $r.boolVal
      doAssert notBool(v, addr r) == 0
      doAssert r.vt == VT_BOOL and r.boolVal != expected, "notBool " & $v & ": " & $r.boolVal

  let echoText = load[proc(a: ptr uint16; r: Out): Status {.stdcall.}](lib,
      symbol1("echoText", etString))
  let textBytes = load[proc(a: ptr uint16; r: Out): Status {.stdcall.}](lib,
      symbol("textBytes", [etString], [etInt32]))

  block text:
    let s = bstr(unitsOf("Jörg 😀"))
    doAssert echoText(cast[ptr uint16](s), addr r) == 0
    expectText(r, "Jörg 😀", "Jörg and a surrogate pair")
    doAssert textBytes(cast[ptr uint16](s), addr r) == 0
    doAssert r.vt == VT_I4 and r.lVal == 10, "UTF-8 bytes of Jörg 😀: " & $r.lVal
    SysFreeString(s)

  block embeddedNul:
    let s = bstr([uint16 'a', 0, uint16 'b'])
    doAssert echoText(cast[ptr uint16](s), addr r) == 0
    doAssert textUnits(r) == @[uint16 'a', 0, uint16 'b'], "embedded NUL kept"
    doAssert VariantClear(addr r) == 0
    doAssert textBytes(cast[ptr uint16](s), addr r) == 0
    doAssert r.lVal == 3
    SysFreeString(s)

  block nullAndEmpty:
    doAssert echoText(nil, addr r) == 0
    expectText(r, "", "null pointer is empty text")
    let s = bstr([])
    doAssert echoText(cast[ptr uint16](s), addr r) == 0
    expectText(r, "", "empty text")
    SysFreeString(s)

  block unpairedSurrogate:
    let s = bstr([uint16 'x', 0xD800'u16, uint16 'y'])
    doAssert echoText(cast[ptr uint16](s), addr r) == 1, "invalid UTF-16 is a bad argument"
    expectText(r,
      "echoText: parameter 'a' is not valid UTF-16 text (unpaired surrogate at character 2)",
      "unpaired surrogate message")
    SysFreeString(s)

  block oddByteLength:
    let bytes = "abc"
    let s = SysAllocStringByteLen(cast[LPCSTR](bytes.cstring), 3)
    doAssert echoText(cast[ptr uint16](s), addr r) == 1, "an odd byte length is a bad argument"
    expectText(r, "echoText: parameter 'a' is not UTF-16 text (odd byte length)", "odd length")
    SysFreeString(s)

  block raised:
    let greet = load[proc(a: ptr uint16; r: Out): Status {.stdcall.}](lib,
        symbol1("greet", etString))
    let s = bstr(unitsOf("Jörg"))
    doAssert greet(cast[ptr uint16](s), addr r) == 0
    expectText(r, "héllo, Jörg", "text out")
    SysFreeString(s)
    doAssert greet(nil, addr r) == 2, "a raised ValueError is status 2"
    expectText(r, "greet: name is empty", "raised message")

  block badResultText:
    let badText = load[proc(r: Out): Status {.stdcall.}](lib, symbol("badText", [], [etString]))
    doAssert badText(addr r) == 2
    expectText(r, "badText: the result is not valid UTF-8 text (byte 2)", "invalid UTF-8 result")

  block noResult:
    let touch = load[proc(r: Out): Status {.stdcall.}](lib, symbol("touch", [], []))
    let callCount = load[proc(r: Out): Status {.stdcall.}](lib,
        symbol("callCount", [], [etInt32]))
    doAssert touch(addr r) == 0
    doAssert r.vt == VT_EMPTY, "no result leaves result Empty"
    doAssert touch(addr r) == 0
    doAssert callCount(addr r) == 0 and r.lVal == 2, "state kept between calls"

  block defects:
    let addInts = load[proc(a, b: int32; r: Out): Status {.stdcall.}](lib,
        symbol("addInts", [etInt32, etInt32], [etInt32]))
    doAssert addInts(high(int32), 1, addr r) == 3, "an overflow is status 3"
    expectText(r, "addInts: over- or underflow", "overflow message")
    doAssert addInts(1, 2, addr r) == 0, "the call after a Defect works"
    doAssert r.vt == VT_I4 and r.lVal == 3
    let charAt = load[proc(a: ptr uint16; b: int32; r: Out): Status {.stdcall.}](lib,
        symbol("charAt", [etString, etInt32], [etInt32]))
    let s = bstr(unitsOf("abc"))
    doAssert charAt(cast[ptr uint16](s), 5, addr r) == 3, "an index error is status 3"
    doAssert textUnits(r)[0 ..< 23] == unitsOf("charAt: index 5 not in "), "index message"
    doAssert VariantClear(addr r) == 0
    doAssert charAt(cast[ptr uint16](s), 1, addr r) == 0 and r.lVal == ord('b')
    SysFreeString(s)

  block nilResult:
    let echoI32 = load[proc(a: int32; r: Out): Status {.stdcall.}](lib,
        symbol1("echoI32", etInt32))
    doAssert echoI32(1, nil) == 1, "a null result pointer is a bad argument"

  block aliasesResolve:
    let aliases = load[proc(a, b: int64; r: Out): Status {.stdcall.}](lib,
        symbol("aliases", [etInt32, etInt64], [etInt32]))
    let narrow = cast[proc(a: int32; b: int64; r: Out): Status {.stdcall.}](aliases)
    doAssert narrow(2, 3, addr r) == 0
    doAssert r.vt == VT_I4 and r.lVal == 5

  block symbolFollowsTypes:
    let retyped = loadLib(retypedDll)
    doAssert retyped != nil, "load " & retypedDll
    let wide = symbol("aliases", [etInt64, etInt64], [etInt64])
    let narrow = symbol("aliases", [etInt32, etInt64], [etInt32])
    doAssert wide != narrow
    doAssert retyped.symAddr(wide) != nil, "retyped DLL exports " & wide
    doAssert retyped.symAddr(narrow) == nil, "retyped DLL has no " & narrow
    # Built without --noMain: DllMain ran NimMain, so the stubs must not run it again.
    let initCount = load[proc(r: Out): Status {.stdcall.}](retyped,
        symbol("initCount", [], [etInt32]))
    for _ in 1..2:
      doAssert initCount(addr r) == 0
      doAssert r.lVal == 1, "a DllMain-started DLL is not started again, got " & $r.lVal
    doAssert lib.symAddr(wide) == nil, "the int32 DLL has no " & wide
    unloadLib(retyped)

  unloadLib(lib)

main()
