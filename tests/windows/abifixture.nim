## The DLL `tabi` builds and calls: one `{.vbaExport.}` proc per case it checks. Parameters
## are named a, b, ... because `tabi` computes each stub's symbol from that signature.
import nimvba/exports

when defined(retyped):
  type Num = int64
else:
  type Num = int32

type
  Id = distinct int64
  Name = distinct string

var calls = 0
var inits {.noinit.}: int32 # zero before NimMain; NimMain runs the next line once

when defined(raceStart):
  var duringInit {.noinit.}: int32
  proc sleepMs(ms: int32) {.importc: "Sleep", dynlib: "kernel32", stdcall.}
  duringInit = 1

inc inits

when defined(raceStart):
  # Sleep so the other first call can enter while NimMain is still running.
  for i in 1 .. 30:
    sleepMs(1)
  duringInit = 0

proc echoI16(a: int16): int16 {.vbaExport.} =
  a

proc echoI32(a: int32): int32 {.vbaExport.} =
  a

proc echoI64(a: int64): int64 {.vbaExport.} =
  a

proc echoInt(a: int): int {.vbaExport.} =
  a

proc echoU8(a: uint8): uint8 {.vbaExport.} =
  a

proc echoF32(a: float32): float32 {.vbaExport.} =
  a

proc echoF64(a: float64): float64 {.vbaExport.} =
  a

proc echoFloat(a: float): float {.vbaExport.} =
  a

proc echoBool(a: bool): bool {.vbaExport.} =
  a

proc notBool(a: bool): bool {.vbaExport.} =
  not a

proc echoText(a: string): string {.vbaExport.} =
  a

proc textBytes(a: string): int32 {.vbaExport.} =
  int32(a.len)

proc greet(a: Name): string {.vbaExport.} =
  if string(a).len == 0:
    raise newException(ValueError, "name is empty")
  "héllo, " & string(a)

proc badText(): string {.vbaExport.} =
  "a\xffb"

proc aliases(a: Num, b: Id): Num {.vbaExport.} =
  a + Num(int64(b))

proc touch() {.vbaExport.} =
  inc calls

proc callCount(): int32 {.vbaExport.} =
  int32(calls)

proc initCount(): int32 {.vbaExport.} =
  when defined(raceStart):
    if duringInit != 0: 99 else: inits
  else:
    inits

proc isRelease(): bool {.vbaExport.} =
  defined(release)

proc addInts(a, b: int32): int32 {.vbaExport.} =
  a + b

proc failedAssert() {.vbaExport.} =
  assert false, "never true"

proc failedDoAssert() {.vbaExport.} =
  doAssert false, "never true either"

proc charAt(a: string, b: int32): int32 {.vbaExport.} =
  int32(ord(a[b]))

when defined(reentry):
  # This module's own top-level code calls one of its stubs: the thread that started the
  # runtime comes back into the DLL while NimMain is still running.
  import winim/inc/objbase
  import nimvba/[registry, types]

  const ownStub =
    symbolFor(ExportInfo(name: "initCount", hasResult: true, resultKind: etInt32))
  proc callOwnStub(r: ptr VARIANT): int32 {.importc: ownStub, stdcall, nodecl.}

  var reentered = -1'i32
  var reenteredText = ""
  var reenteredValue = -1'i32

  block:
    var v: VARIANT
    reentered = callOwnStub(addr v)
    if v.vt == VT_BSTR:
      reenteredText = $cast[WideCString](v.bstrVal)
    elif v.vt == VT_I4:
      reenteredValue = v.lVal
    discard VariantClear(addr v)

  proc reentryStatus(): int32 {.vbaExport.} =
    reentered

  proc reentryText(): string {.vbaExport.} =
    reenteredText

  proc reentryValue(): int32 {.vbaExport.} =
    reenteredValue
