## Under Wine: builds an x64 DLL of `{.vbaExport.}` procs and calls each stub through its C
## signature `int32 __stdcall <name>_<hash8>(<arguments>, VARIANT *result)`.
## Saw fail first: before the stub existed no `<name>_<hash8>` symbol was exported. Writing the
## Nim `bool` (1) instead of VT_BOOL's -1 fails `bools`; dropping the unpaired-surrogate or the
## odd-length check accepts that text; a lenient result conversion returns U+FFFD for
## `badText`; dropping the null `result` check crashes `nilResult`. A plain bool for the first
## call let two `CreateThread` callers of a fresh load both run NimMain (`raceStart`:
## `NimMain did not finish once: round 1 rc 0 status 0,0 value 2,2`). Dropping the idle
## claim let a DllMain-started DLL run NimMain again (init count 2). Dropping the wait
## crashed that race (page fault on execute access to 0). Mapping a failed assert to
## status 2 failed `an assert is status 3, got 2`. Before the thread-local starter flag, a
## fixture whose top-level code calls its own stub never came back (`reentry`: timed out);
## not setting or not testing the flag does the same. Not clearing it refuses the next
## call (`echoI16(v, addr r) == 0`); a flag that is not thread-local crashes the race as
## dropping the wait does; a stub that ignores the refusal fails `the re-entrant call is
## status 3, got 0`. An assert without its message fails `assert message`; a proc whose
## doAssert does not fail fails `a doAssert is status 3`.
## Built without `--skipParentCfg` the debug fixture is a release DLL (`the debug fixture
## is a debug build`). Expecting status 3 from a `--noMain:off` fixture whose top-level
## code calls its own stub is wrong: that call returns status 0 and the value 1. The case
## fails `a call while a DllMain-started DLL starts is status 0, got <n>` or `that call
## returned the value, got <n>` (`got 2` when the start runs twice).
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
  ## Builds the fixture as `<outDir>/<name>.dll` and returns that path. The project's
  ## config.nims adds `-d:release` to every `--app:lib` build under this tree; only
  ## `--skipParentCfg` in `flags` gives a debug DLL.
  let nim = quoteShell(getCurrentCompilerExe())
  let src = root & "/tests/windows/abifixture.nim"
  var cmd = nim & " c --hints:off --warnings:off --app:lib " & flags
  if crossBuild:
    let (lines, code) =
      gorgeEx("cd " & quoteShell(root) & " && " & nim & " --hints:off winFlags")
    doAssert code == 0, lines
    for flag in lines.splitLines:
      if flag.len > 0:
        cmd.add " " & quoteShell(flag)
  when defined(release) or defined(danger):
    cmd.add " -d:release"
  cmd.add " --path:" & quoteShell(root & "/src") & " --path:" &
    quoteShell(root & "/deps/winim") & " --nimcache:" &
    quoteShell(outDir & "/" & name & "-cache") & " -o:" &
    quoteShell(outDir & "/" & name & ".dll") & " " & quoteShell(src)
  let (output, code) = gorgeEx(cmd)
  doAssert code == 0, "fixture build failed:\n" & cmd & "\n" & output
  name & ".dll"

const
  mainDll = buildFixture("abifixture", "--noMain")
  retypedDll = buildFixture("abiretyped", "-d:retyped")
  raceDll = buildFixture("abirace", "--noMain -d:raceStart")
  dllMainDll = buildFixture("abidllmain", "--noMain:off")
  reentryDll = buildFixture("abireentry", "--noMain -d:reentry")
  dllCallDll = buildFixture("abidllcall", "--noMain:off -d:reentry")
  debugDll = buildFixture("abidebug", "--skipParentCfg --noMain")

type
  Status = int32
  Out = ptr VARIANT

proc symbol(
    name: string, params: openArray[ExportType], res: openArray[ExportType]
): string =
  ## The symbol of `name(a, b, ...)` with the given resolved types (`res` empty: no result).
  ## Text is `vsText`; anything else is a scalar. A result makes a function, otherwise a sub.
  var e = ExportInfo(
    name: name, hasResult: res.len > 0, form: if res.len > 0: efFunction else: efSub
  )
  for i, t in params:
    e.params.add ExportParam(
      name: $chr(ord('a') + i), kind: t, shape: if t == etString: vsText else: vsScalar
    )
  if res.len > 0:
    e.resultKind = res[0]
    e.resultShape = if res[0] == etString: vsText else: vsScalar
  symbolFor(e)

proc symbol1(name: string, t: ExportType): string =
  symbol(name, [t], [t])

proc load[T](lib: LibHandle, name: string): T =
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
  result = SysAllocStringLen(
    if units.len > 0:
      unsafeAddr units[0]
    else:
      nil,
    UINT(units.len),
  )
  doAssert pointer(result) != nil

proc textUnits(v: VARIANT): seq[uint16] =
  doAssert v.vt == VT_BSTR, "a text result, got VARTYPE " & $v.vt
  let data = cast[ptr UncheckedArray[uint16]](v.bstrVal)
  for i in 0 ..< int(SysStringLen(v.bstrVal)):
    result.add data[i]

proc expectText(v: var VARIANT, expected: string, context: string) =
  let got = textUnits(v)
  doAssert got == unitsOf(expected),
    context & ": got " & $got & ", expected " & expected
  doAssert VariantClear(addr v) == 0

proc expectTextEnds(v: var VARIANT, prefix, suffix, context: string) =
  ## The text starts with `prefix` and ends with `suffix`: between them an assert message
  ## holds a source position that differs from build to build.
  let got = textUnits(v)
  let head = unitsOf(prefix)
  let tail = unitsOf(suffix)
  doAssert got.len >= head.len + tail.len and got[0 ..< head.len] == head and
    got[got.len - tail.len .. ^1] == tail,
    context & ": got " & $got & ", expected " & prefix & " ... " & suffix
  doAssert VariantClear(addr v) == 0

{.
  emit: """
typedef int (__stdcall *NimvbaFn)(void *);
typedef int (__stdcall *NimvbaYield)(void);
typedef void *(__stdcall *NimvbaCreate)(void *, unsigned long long,
    unsigned long (__stdcall *)(void *), void *, unsigned long, unsigned long *);
typedef unsigned long (__stdcall *NimvbaWait)(void *, unsigned long);
typedef int (__stdcall *NimvbaClose)(void *);

typedef struct {
  NimvbaFn fn;
  volatile long status;
  volatile long lVal;
} NimvbaSlot;

static volatile long nimvbaGate;
static volatile long nimvbaArrived;
static NimvbaYield nimvbaYield;

static unsigned long __stdcall nimvbaRaceThread(void *param) {
  NimvbaSlot *s = (NimvbaSlot *)param;
  unsigned char raw[16];
  int i;
  __sync_fetch_and_add(&nimvbaArrived, 1);
  while (nimvbaGate == 0)
    nimvbaYield();
  for (i = 0; i < 16; ++i)
    raw[i] = 0;
  s->status = s->fn(raw);
  s->lVal = (*(unsigned short *)raw == 3) ? *(long *)(raw + 8) : -1;
  return 0;
}

int nimvbaRaceOnce(NimvbaFn fn, NimvbaYield yieldFn, NimvbaCreate createFn,
    NimvbaWait waitFn, NimvbaClose closeFn, int *aStatus, int *aVal,
    int *bStatus, int *bVal) {
  NimvbaSlot a, b;
  void *ta, *tb;
  a.fn = fn;
  a.status = 0;
  a.lVal = 0;
  b.fn = fn;
  b.status = 0;
  b.lVal = 0;
  nimvbaYield = yieldFn;
  nimvbaGate = 0;
  nimvbaArrived = 0;
  ta = createFn(0, 0, nimvbaRaceThread, &a, 0, 0);
  tb = createFn(0, 0, nimvbaRaceThread, &b, 0, 0);
  if (ta == 0 || tb == 0) return -1;
  while (nimvbaArrived < 2)
    nimvbaYield();
  __sync_fetch_and_add(&nimvbaGate, 1);
  if (waitFn(ta, 30000) != 0) return -2;
  if (waitFn(tb, 30000) != 0) return -3;
  closeFn(ta);
  closeFn(tb);
  *aStatus = (int)a.status;
  *aVal = (int)a.lVal;
  *bStatus = (int)b.status;
  *bVal = (int)b.lVal;
  return 0;
}
"""
.}

proc raceOnce(
  fn, yieldFn, createFn, waitFn, closeFn: pointer,
  aStatus, aVal, bStatus, bVal: ptr int32,
): int32 {.importc: "nimvbaRaceOnce", nodecl.}

proc checkBugs(lib: LibHandle, build: string) =
  ## A bug Nim detects is status 3 with its message, and the next call works.
  var r: VARIANT
  let addInts = load[proc(a, b: int32, r: Out): Status {.stdcall.}](
    lib, symbol("addInts", [etInt32, etInt32], [etInt32])
  )
  doAssert addInts(high(int32), 1, addr r) == 3, build & ": an overflow is status 3"
  expectText(r, "addInts: over- or underflow", build & ": overflow message")
  doAssert addInts(1, 2, addr r) == 0, build & ": the call after a Defect works"
  doAssert r.vt == VT_I4 and r.lVal == 3
  let charAt = load[proc(a: ptr uint16, b: int32, r: Out): Status {.stdcall.}](
    lib, symbol("charAt", [etString, etInt32], [etInt32])
  )
  let s = bstr(unitsOf("abc"))
  doAssert charAt(cast[ptr uint16](s), 5, addr r) == 3,
    build & ": an index error is status 3"
  doAssert textUnits(r)[0 ..< 23] == unitsOf("charAt: index 5 not in "),
    build & ": index message"
  doAssert VariantClear(addr r) == 0
  doAssert charAt(cast[ptr uint16](s), 1, addr r) == 0 and r.lVal == ord('b')
  SysFreeString(s)
  let failedAssert =
    load[proc(r: Out): Status {.stdcall.}](lib, symbol("failedAssert", [], []))
  let asserted = failedAssert(addr r)
  doAssert asserted == 3, "an assert is status 3, got " & $asserted
  expectTextEnds(r, "failedAssert: ", "`false` never true", "assert message")
  let failedDoAssert =
    load[proc(r: Out): Status {.stdcall.}](lib, symbol("failedDoAssert", [], []))
  doAssert failedDoAssert(addr r) == 3, "a doAssert is status 3"
  expectTextEnds(r, "failedDoAssert: ", "`false` never true either", "doAssert message")

proc main() =
  let lib = loadLib(mainDll)
  doAssert lib != nil, "load " & mainDll
  var r: VARIANT

  block startsItself:
    # No NimMain or init call anywhere: the first stub call starts the runtime, once.
    let initCount =
      load[proc(r: Out): Status {.stdcall.}](lib, symbol("initCount", [], [etInt32]))
    doAssert initCount(addr r) == 0
    doAssert r.vt == VT_I4 and r.lVal == 1, "runtime started once, got " & $r.lVal

  block numbers:
    let echoI16 =
      load[proc(a: int16, r: Out): Status {.stdcall.}](lib, symbol1("echoI16", etInt16))
    for v in [low(int16), -1'i16, 0, high(int16)]:
      doAssert echoI16(v, addr r) == 0
      doAssert r.vt == VT_I2 and r.iVal == v, "int16 " & $v
    let echoI32 =
      load[proc(a: int32, r: Out): Status {.stdcall.}](lib, symbol1("echoI32", etInt32))
    for v in [low(int32), 7'i32, high(int32)]:
      doAssert echoI32(v, addr r) == 0
      doAssert r.vt == VT_I4 and r.lVal == v, "int32 " & $v
    for (name, t) in [("echoI64", etInt64), ("echoInt", etInt)]:
      let f = load[proc(a: int64, r: Out): Status {.stdcall.}](lib, symbol1(name, t))
      for v in [low(int64), -5'i64, high(int64)]:
        doAssert f(v, addr r) == 0
        doAssert r.vt == VT_I8 and r.llVal == v, name & " " & $v
    let echoU8 =
      load[proc(a: uint8, r: Out): Status {.stdcall.}](lib, symbol1("echoU8", etUInt8))
    for v in [0'u8, 200, 255]:
      doAssert echoU8(v, addr r) == 0
      doAssert r.vt == VT_UI1 and r.bVal == v, "uint8 " & $v
    let echoF32 = load[proc(a: float32, r: Out): Status {.stdcall.}](
      lib, symbol1("echoF32", etFloat32)
    )
    doAssert echoF32(1.5'f32, addr r) == 0
    doAssert r.vt == VT_R4 and r.fltVal == 1.5'f32
    for (name, t) in [("echoF64", etFloat64), ("echoFloat", etFloat64)]:
      let f = load[proc(a: float64, r: Out): Status {.stdcall.}](lib, symbol1(name, t))
      for v in [-2.25e300, 0.1, 0.0]:
        doAssert f(v, addr r) == 0
        doAssert r.vt == VT_R8 and r.dblVal == v, name & " " & $v

  block bools:
    let echoBool =
      load[proc(a: int32, r: Out): Status {.stdcall.}](lib, symbol1("echoBool", etBool))
    let notBool =
      load[proc(a: int32, r: Out): Status {.stdcall.}](lib, symbol1("notBool", etBool))
    for (v, expected) in [
      (-1'i32, VARIANT_TRUE),
      (0'i32, VARIANT_FALSE),
      (1'i32, VARIANT_TRUE),
      (256'i32, VARIANT_TRUE),
    ]:
      doAssert echoBool(v, addr r) == 0
      doAssert r.vt == VT_BOOL and r.boolVal == expected,
        "echoBool " & $v & ": " & $r.boolVal
      doAssert notBool(v, addr r) == 0
      doAssert r.vt == VT_BOOL and r.boolVal != expected,
        "notBool " & $v & ": " & $r.boolVal

  let echoText = load[proc(a: ptr uint16, r: Out): Status {.stdcall.}](
    lib, symbol1("echoText", etString)
  )
  let textBytes = load[proc(a: ptr uint16, r: Out): Status {.stdcall.}](
    lib, symbol("textBytes", [etString], [etInt32])
  )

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
    doAssert echoText(cast[ptr uint16](s), addr r) == 1,
      "invalid UTF-16 is a bad argument"
    expectText(
      r,
      "echoText: parameter 'a' is not valid UTF-16 text (unpaired surrogate at character 2)",
      "unpaired surrogate message",
    )
    SysFreeString(s)

  block oddByteLength:
    let bytes = "abc"
    let s = SysAllocStringByteLen(cast[LPCSTR](bytes.cstring), 3)
    doAssert echoText(cast[ptr uint16](s), addr r) == 1,
      "an odd byte length is a bad argument"
    expectText(
      r, "echoText: parameter 'a' is not UTF-16 text (odd byte length)", "odd length"
    )
    SysFreeString(s)

  block raised:
    let greet = load[proc(a: ptr uint16, r: Out): Status {.stdcall.}](
      lib, symbol1("greet", etString)
    )
    let s = bstr(unitsOf("Jörg"))
    doAssert greet(cast[ptr uint16](s), addr r) == 0
    expectText(r, "héllo, Jörg", "text out")
    SysFreeString(s)
    doAssert greet(nil, addr r) == 2, "a raised ValueError is status 2"
    expectText(r, "greet: name is empty", "raised message")

  block badResultText:
    let badText =
      load[proc(r: Out): Status {.stdcall.}](lib, symbol("badText", [], [etString]))
    doAssert badText(addr r) == 2
    expectText(
      r, "badText: the result is not valid UTF-8 text (byte 2)", "invalid UTF-8 result"
    )

  block noResult:
    let touch = load[proc(r: Out): Status {.stdcall.}](lib, symbol("touch", [], []))
    let callCount =
      load[proc(r: Out): Status {.stdcall.}](lib, symbol("callCount", [], [etInt32]))
    doAssert touch(addr r) == 0
    doAssert r.vt == VT_EMPTY, "no result leaves result Empty"
    doAssert touch(addr r) == 0
    doAssert callCount(addr r) == 0 and r.lVal == 2, "state kept between calls"

  block bugsInRelease:
    let isRelease =
      load[proc(r: Out): Status {.stdcall.}](lib, symbol("isRelease", [], [etBool]))
    doAssert isRelease(addr r) == 0 and r.boolVal == VARIANT_TRUE,
      "the main fixture is -d:release"
    checkBugs(lib, "release")

  block nilResult:
    let echoI32 =
      load[proc(a: int32, r: Out): Status {.stdcall.}](lib, symbol1("echoI32", etInt32))
    doAssert echoI32(1, nil) == 1, "a null result pointer is a bad argument"

  block aliasesResolve:
    let aliases = load[proc(a, b: int64, r: Out): Status {.stdcall.}](
      lib, symbol("aliases", [etInt32, etInt64], [etInt32])
    )
    let narrow = cast[proc(a: int32, b: int64, r: Out): Status {.stdcall.}](aliases)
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
    # config.nims adds --noMain to this build too: it has no DllMain, and its first stub
    # call starts it, once.
    let initCount = load[proc(r: Out): Status {.stdcall.}](
      retyped, symbol("initCount", [], [etInt32])
    )
    for _ in 1 .. 2:
      doAssert initCount(addr r) == 0
      doAssert r.lVal == 1, "the retyped DLL is started once, got " & $r.lVal
    doAssert lib.symAddr(wide) == nil, "the int32 DLL has no " & wide
    unloadLib(retyped)

  unloadLib(lib)

  block dllMainStartsOnce:
    # config.nims turns --noMain on for a DLL. This build turns it off, so DllMain ran
    # NimMain and the stub must not run it again.
    let started = loadLib(dllMainDll)
    doAssert started != nil, "load " & dllMainDll
    let initCount = load[proc(r: Out): Status {.stdcall.}](
      started, symbol("initCount", [], [etInt32])
    )
    for _ in 1 .. 2:
      doAssert initCount(addr r) == 0
      doAssert r.lVal == 1, "a DllMain-started DLL is not started again, got " & $r.lVal
    unloadLib(started)

  block bugsInDebug:
    # A DLL without -d:release (no optimisation, stack traces on): the same statuses and
    # messages as the release DLL.
    let debug = loadLib(debugDll)
    doAssert debug != nil, "load " & debugDll
    let isRelease =
      load[proc(r: Out): Status {.stdcall.}](debug, symbol("isRelease", [], [etBool]))
    doAssert isRelease(addr r) == 0 and r.boolVal == VARIANT_FALSE,
      "the debug fixture is a debug build"
    checkBugs(debug, "debug")
    unloadLib(debug)

  block reentry:
    # The fixture's top-level code calls one of its own stubs, so the thread that runs
    # NimMain comes back into the DLL before the start has finished. That call is refused
    # with status 3 and a text, it does not wait for itself, and the start goes on.
    let again = loadLib(reentryDll)
    doAssert again != nil, "load " & reentryDll
    let reentryStatus = load[proc(r: Out): Status {.stdcall.}](
      again, symbol("reentryStatus", [], [etInt32])
    )
    doAssert reentryStatus(addr r) == 0, "the call that starts the DLL works"
    doAssert r.vt == VT_I4 and r.lVal == 3,
      "the re-entrant call is status 3, got " & $r.lVal
    let reentryText = load[proc(r: Out): Status {.stdcall.}](
      again, symbol("reentryText", [], [etString])
    )
    doAssert reentryText(addr r) == 0
    expectText(r, "initCount: called while the library is starting", "re-entry text")
    let initCount =
      load[proc(r: Out): Status {.stdcall.}](again, symbol("initCount", [], [etInt32]))
    doAssert initCount(addr r) == 0, "the call after the start works"
    doAssert r.lVal == 1, "the runtime started once, got " & $r.lVal
    unloadLib(again)

  block dllMainCall:
    # Built without --noMain, Windows starts the runtime when the DLL is loaded. The
    # fixture's top-level code calls its own stub during that start: status 0 and the
    # value, not status 3.
    let during = loadLib(dllCallDll)
    doAssert during != nil, "load " & dllCallDll
    let reentryStatus = load[proc(r: Out): Status {.stdcall.}](
      during, symbol("reentryStatus", [], [etInt32])
    )
    doAssert reentryStatus(addr r) == 0,
      "reading the call made while the DLL loaded works"
    doAssert r.vt == VT_I4 and r.lVal == 0,
      "a call while a DllMain-started DLL starts is status 0, got " & $r.lVal
    let reentryValue = load[proc(r: Out): Status {.stdcall.}](
      during, symbol("reentryValue", [], [etInt32])
    )
    doAssert reentryValue(addr r) == 0
    doAssert r.vt == VT_I4 and r.lVal == 1,
      "that call returned the value, got " & $r.lVal
    unloadLib(during)

  block raceStart:
    # Two C threads (CreateThread) race the first call of a fresh DLL load. A copy per
    # round is a new mapping, so static data starts at zero even if an earlier copy stays
    # loaded. 99 means the call ran while the DLL was still inside NimMain.
    let dir = getAppFilename().parentDir
    let src = dir / raceDll
    doAssert fileExists(src), "race fixture beside the test: " & src
    let k32 = loadLib("kernel32.dll")
    doAssert k32 != nil, "kernel32"
    proc k32sym(name: string): pointer =
      result = k32.symAddr(name)
      doAssert result != nil, "kernel32 exports " & name

    let pYield = k32sym("SwitchToThread")
    let pCreate = k32sym("CreateThread")
    let pWait = k32sym("WaitForSingleObject")
    let pClose = k32sym("CloseHandle")
    let sym = symbol("initCount", [], [etInt32])
    const rounds = 24
    for i in 1 .. rounds:
      let path = dir / ("abirace" & $i & ".dll")
      copyFile(src, path)
      let fresh = loadLib(path)
      doAssert fresh != nil, "fresh load " & path
      let fn = fresh.symAddr(sym)
      doAssert fn != nil, "fresh dll exports " & sym
      var aStatus, aVal, bStatus, bVal: int32
      let rc = raceOnce(
        fn,
        pYield,
        pCreate,
        pWait,
        pClose,
        addr aStatus,
        addr aVal,
        addr bStatus,
        addr bVal,
      )
      let detail =
        "round " & $i & " rc " & $rc & " status " & $aStatus & "," & $bStatus & " value " &
        $aVal & "," & $bVal
      doAssert rc == 0, "race did not finish: " & detail
      doAssert aStatus == 0 and bStatus == 0, "race call failed: " & detail
      doAssert aVal == 1 and bVal == 1, "NimMain did not finish once: " & detail
      unloadLib(fresh)

main()
