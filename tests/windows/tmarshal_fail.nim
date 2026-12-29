## Under Wine: makes each OleAut call of the marshalling layer fail through its fault seam
## (`nimvba/faults`, compiled in by `tmarshal_fail.nims`), on each use a stub makes of it,
## and checks the status and text, the caller's Variants bit for bit, and a ledger of every
## BSTR and array made and freed (a leak or a second free fails).
## Without the seam's include in marshal.nim the chosen use does not fail (`seam`: the
## second write fails). Saw fail first: ignoring a failed unlock (read or write) fails
## `everyUse` with status 0; reporting it after the block already failed replaces that
## message (`firstFailureWins`); a map reporting a result it cannot allocate as an argument
## error fails `allocations` with status 1; freeing a replaced value inside `commit` left
## `growBoth`'s first variable changed when the second free failed (`everyUse`, D42), and
## re-reading a typed array's element type in `commit` does the same for `scaleBoth`, also
## with one variable passed for both parameters, dimensioned or not (`again`: the last
## SafeArrayGetVartype failing left both inputs changed);
## a map whose cleanup does not cover its input's unlock leaves the result in `dest`
## (`mapLeavesResultEmpty`); not freeing the replaced value leaks it (`everyUse`, without a
## failure); keeping the new value as the old one is a double free (`everyUse`).
## A lock that succeeds and yields no data pointer, forced through the `calls` slot, is
## refused with the lock's message and unlocked (`noDataAfterLock`). Saw fail first: without
## marshal's nil-data check, "returned: " (the borrow ran its body); without its unlock
## before the raise, "locks left: 1".
## Losing the failing Double's location or leaving a partially written result fails
## `numberMapRestoresResult`.
import std/[assertions, dynlib, os, strutils, tables]
import winim/inc/[objbase, windef, winerror]
import nimvba/[cell, exports, faults, marshal, registry]

var slotCreates = 0

proc countingCreate(
    vt: VARTYPE, dims: UINT, bounds: ptr SAFEARRAYBOUND
): ptr SAFEARRAY {.stdcall, raises: [].} =
  inc slotCreates
  realCalls().safeArrayCreate(vt, dims, bounds)

block seam:
  # The chosen use fails and never reaches the slot; the uses before and after do.
  resetFaults()
  calls.safeArrayCreate = countingCreate
  failOn(ocSafeArrayCreate, 2)
  var outcomes: seq[bool] = @[]
  for i in 1 .. 3:
    var v: VARIANT
    try:
      write[seq[float64]](addr v, @[1.0, 2.0])
      outcomes.add true
      doAssert VariantClear(addr v) == S_OK
    except MarshalError as e:
      doAssert e.msg == "the result could not be allocated", e.msg
      doAssert v.vt == VT_EMPTY, "a failed write leaves the result Empty"
      outcomes.add false
  doAssert outcomes == @[true, false, true], "the second use fails: " & $outcomes
  doAssert uses(ocSafeArrayCreate) == 3, "uses " & $uses(ocSafeArrayCreate)
  doAssert slotCreates == 2, "the failed use never reaches the slot: " & $slotCreates
  resetFaults()
  calls = realCalls()

proc lockWithoutData(
    sa: ptr SAFEARRAY, data: ptr pointer
): HRESULT {.stdcall, raises: [].} =
  # Locks the array and yields no data pointer.
  result = realCalls().safeArrayAccessData(sa, data)
  data[] = nil

block noDataAfterLock:
  # A lock that succeeds without data is undone and refused with the lock's own message.
  resetFaults()
  calls.safeArrayAccessData = lockWithoutData
  var bound = SAFEARRAYBOUND(cElements: 2, lLbound: 0)
  var input: VARIANT
  input.vt = VT_ARRAY or VT_R8
  input.parray = SafeArrayCreate(VT_R8, 1, addr bound)
  doAssert input.parray != nil, "noDataAfterLock setup"
  var message = ""
  try:
    withBorrow(addr input, view):
      discard
  except MarshalError as e:
    message = e.msg
  calls = realCalls()
  doAssert message == "the worksheet array could not be locked", "returned: " & message
  doAssert input.parray.cLocks == 0, "locks left: " & $input.parray.cLocks
  doAssert VariantClear(addr input) == S_OK

# ---------------------------------------------------------------------------
# The ledger: every BSTR and array made through the seam, and every release
# ---------------------------------------------------------------------------

let real = realCalls()
var
  ledger: Table[pointer, bool] ## true while alive
  problems: seq[string] ## what a hook saw; a hook cannot assert inside a stub
  newArrays: seq[pointer] ## the arrays SafeArrayCreate made since `run` called the stub

proc made(p: pointer, what: string) =
  if ledger.getOrDefault(p, false):
    problems.add what & " returned a pointer that is still alive"
  ledger[p] = true

proc elementCount(sa: ptr SAFEARRAY): int =
  let bounds = cast[ptr UncheckedArray[SAFEARRAYBOUND]](addr sa.rgsabound[0])
  result = 1
  for i in 0 ..< int(sa.cDims):
    result *= int(bounds[i].cElements)

proc arrayOwns(sa: ptr SAFEARRAY, into: var seq[pointer]) {.raises: [].}

proc variantOwns(v: VARIANT, into: var seq[pointer]) =
  ## What clearing `v` frees: its BSTR, or its array and the BSTRs inside.
  if (v.vt and VT_BYREF) != 0:
    return
  if (v.vt and VT_ARRAY) != 0:
    arrayOwns(v.parray, into)
  elif v.vt == VT_BSTR and pointer(v.bstrVal) != nil:
    into.add pointer(v.bstrVal)

proc arrayOwns(sa: ptr SAFEARRAY, into: var seq[pointer]) {.raises: [].} =
  if sa == nil:
    return
  into.add sa
  let n = elementCount(sa)
  if n == 0 or sa.pvData == nil:
    return
  if (sa.fFeatures and FADF_BSTR) != 0:
    let texts = cast[ptr UncheckedArray[BSTR]](sa.pvData)
    for i in 0 ..< n:
      if pointer(texts[i]) != nil:
        into.add pointer(texts[i])
  elif (sa.fFeatures and FADF_VARIANT) != 0:
    let slots = cast[ptr UncheckedArray[VARIANT]](sa.pvData)
    for i in 0 ..< n:
      variantOwns(slots[i], into)

proc releasable(owned: seq[pointer], what: string): bool =
  ## False, with a problem, when one of `owned` is not alive: a double or unknown free.
  result = true
  for p in owned:
    if not ledger.getOrDefault(p, false):
      problems.add what & " frees a pointer that is not alive"
      result = false

proc released(owned: seq[pointer]) =
  for p in owned:
    ledger[p] = false

proc ledgerAlloc(text: ptr OLECHAR, n: UINT): BSTR {.stdcall, raises: [].} =
  result = real.sysAllocStringLen(text, n)
  if pointer(result) != nil:
    made(pointer(result), "SysAllocStringLen")

proc ledgerCreate(
    vt: VARTYPE, dims: UINT, bounds: ptr SAFEARRAYBOUND
): ptr SAFEARRAY {.stdcall, raises: [].} =
  result = real.safeArrayCreate(vt, dims, bounds)
  if result != nil:
    made(result, "SafeArrayCreate")
    newArrays.add result

proc ledgerClear(v: ptr VARIANT): HRESULT {.stdcall, raises: [].} =
  var owned: seq[pointer] = @[]
  variantOwns(v[], owned)
  if not releasable(owned, "VariantClear"):
    return E_INVALIDARG
  result = real.variantClear(v)
  if result == S_OK:
    released(owned)

proc ledgerDestroy(sa: ptr SAFEARRAY): HRESULT {.stdcall, raises: [].} =
  var owned: seq[pointer] = @[]
  arrayOwns(sa, owned)
  if not releasable(owned, "SafeArrayDestroy"):
    return E_INVALIDARG
  result = real.safeArrayDestroy(sa)
  if result == S_OK:
    released(owned)

proc alive(): int =
  for live in ledger.values:
    if live:
      inc result

# ---------------------------------------------------------------------------
# Exports called through their stubs
# ---------------------------------------------------------------------------

proc sumList(xs: seq[float64]): float64 {.vbaExport.} =
  for x in xs:
    result += x

proc countCells(t: seq[seq[Cell]]): int32 {.vbaExport.} =
  for row in t:
    result += int32(row.len)

proc words(n: int32): seq[string] {.vbaExport.} =
  for i in 1 .. n:
    result.add "w" & $i

proc grid(rows, cols: int32): seq[seq[string]] {.vbaExport.} =
  for r in 1 .. rows:
    var line: seq[string] = @[]
    for c in 1 .. cols:
      line.add $r & $c
    result.add line

proc numbers(n: int32): seq[seq[float64]] {.vbaExport.} =
  for r in 1 .. n:
    var line: seq[float64] = @[]
    for c in 1 .. n:
      line.add float64(r * 10 + c)
    result.add line

proc greet(): string {.vbaExport.} =
  "hello"

proc shout(s: string): string {.vbaExport.} =
  s & "!"

proc grow(xs: var seq[string]) {.vbaExport.} =
  xs.add "d"

proc scale(xs: var seq[float64]) {.vbaExport.} =
  for x in xs.mitems:
    x *= 2

proc scaleBoth(a, b: var seq[float64]) {.vbaExport.} =
  for x in a.mitems:
    x *= 2
  for x in b.mitems:
    x *= 3

proc badWords(): seq[string] {.vbaExport.} =
  @["a", "\xff", "c"]

proc growBoth(a: var seq[float64], b: var seq[string]) {.vbaExport.} =
  a.add 4
  b.add "d"

proc labelled(xs: var seq[float64]): seq[string] {.vbaExport.} =
  for x in xs.mitems:
    result.add $x
    x += 1

proc tag(c: Cell): Cell {.vbaMap.} =
  stringCell(c.text & "!")

proc half(x: float64): float64 {.vbaMap.} =
  x / 2

let program = loadLib(getAppFilename())
doAssert program != nil, "the test program can find its own exports"

proc stubAddr(symbol: string): pointer =
  result = program.symAddr(symbol)
  doAssert result != nil, "the test program exports " & symbol

template stub(name: static string, T: typedesc): untyped =
  cast[T](stubAddr(static(vbaExports()[findVbaExport(name)].symbol)))

type
  Fn1 = proc(a, output: ptr VARIANT): int32 {.stdcall.}
  Fn2 = proc(a, b, output: ptr VARIANT): int32 {.stdcall.}
  FnN = proc(n: int32, output: ptr VARIANT): int32 {.stdcall.}
  FnRC = proc(rows, cols: int32, output: ptr VARIANT): int32 {.stdcall.}
  Fn0 = proc(output: ptr VARIANT): int32 {.stdcall.}
  FnText = proc(s: ptr uint16, output: ptr VARIANT): int32 {.stdcall.}

# ---------------------------------------------------------------------------
# Inputs as VBA passes them, made through the ledger
# ---------------------------------------------------------------------------

type
  Input = enum
    doubles ## a Variant holding a Double array (1 To 3)
    typedDoubles ## `Dim a() As Double`, passed by reference (1 To 3)
    undimmed ## `Dim a() As Double` never dimensioned, passed by reference
    again ## input 0's typed array variable passed again: a second Variant on its slot
    texts ## a Variant holding a Variant array of text (1 To 3)
    table ## a Variant holding a 2 x 2 Variant array of text
    oneText ## a Variant holding text
    rawText ## a BSTR passed by value (StrPtr)
    oddText ## a BSTR of 3 bytes passed by value
    surrogate ## like `table`, with a lone high surrogate at row 2, column 1

  Bound = tuple[count: uint32, lo: int32]
  Shot = object ## A caller's Variant bit for bit, with its array and the text inside.
    bytes: array[24, byte]
    hasArray: bool
    header: tuple[dims, features: uint16, size, locks: uint32, data: pointer]
    bounds: seq[Bound]
    data: seq[byte]
    text: seq[seq[uint16]]

var holders: array[4, ptr SAFEARRAY] ## typed arrays' variables, as VBA holds them

proc bstr(s: string): BSTR =
  var units = newSeq[uint16](s.len)
  for i, ch in s:
    units[i] = uint16(ch)
  result = ledgerAlloc(cast[ptr OLECHAR](addr units[0]), UINT(units.len))
  doAssert pointer(result) != nil

proc fresh(vt: VARTYPE, counts: openArray[int]): ptr SAFEARRAY =
  var bounds: array[2, SAFEARRAYBOUND]
  for i, n in counts:
    bounds[i] = SAFEARRAYBOUND(cElements: ULONG(n), lLbound: 1)
  result = ledgerCreate(vt, UINT(counts.len), addr bounds[0])
  doAssert result != nil

proc textArray(counts: openArray[int], first: char): ptr SAFEARRAY =
  result = fresh(VT_VARIANT, counts)
  let slots = cast[ptr UncheckedArray[VARIANT]](result.pvData)
  for i in 0 ..< elementCount(result):
    slots[i].vt = VT_BSTR
    slots[i].bstrVal = bstr($char(ord(first) + i))

proc doubleArray(): ptr SAFEARRAY =
  result = fresh(VT_R8, [3])
  let nums = cast[ptr UncheckedArray[float64]](result.pvData)
  for i in 0 .. 2:
    nums[i] = float64(i + 1)

proc make(kind: Input, slot: int): VARIANT =
  case kind
  of doubles:
    result.vt = VT_ARRAY or VT_R8
    result.parray = doubleArray()
  of typedDoubles:
    holders[slot] = doubleArray()
    result.vt = VT_BYREF or VT_ARRAY or VT_R8
    result.pparray = addr holders[slot]
  of undimmed:
    holders[slot] = nil
    result.vt = VT_BYREF or VT_ARRAY or VT_R8
    result.pparray = addr holders[slot]
  of again:
    result.vt = VT_BYREF or VT_ARRAY or VT_R8
    result.pparray = addr holders[0]
  of texts:
    result.vt = VT_ARRAY or VT_VARIANT
    result.parray = textArray([3], 'a')
  of table:
    result.vt = VT_ARRAY or VT_VARIANT
    result.parray = textArray([2, 2], 'a')
  of oneText, rawText:
    result.vt = VT_BSTR
    result.bstrVal = bstr("a")
  of oddText:
    result.vt = VT_BSTR
    result.bstrVal = bstr("ab")
    cast[ptr uint32](cast[uint](result.bstrVal) - 4)[] = 3
  of surrogate:
    result = make(table, slot)
    let slots = cast[ptr UncheckedArray[VARIANT]](result.parray.pvData)
    cast[ptr uint16](slots[1].bstrVal)[] = 0xD800

proc unmake(v: var VARIANT) =
  if (v.vt and VT_BYREF) != 0:
    # Two Variants on one slot: the first frees its array, the second finds the slot empty.
    if v.pparray[] != nil:
      doAssert ledgerDestroy(v.pparray[]) == S_OK, "the test frees its typed array"
      v.pparray[] = nil
  else:
    doAssert ledgerClear(addr v) == S_OK, "the test frees its value"

proc arrayOf(v: VARIANT): ptr SAFEARRAY =
  if (v.vt and VT_ARRAY) == 0:
    nil
  elif (v.vt and VT_BYREF) != 0:
    v.pparray[]
  else:
    v.parray

proc unitsOf(b: BSTR): seq[uint16] =
  if pointer(b) == nil:
    return @[]
  let n = SysStringLen(b)
  result = newSeq[uint16](n)
  if n > 0:
    copyMem(addr result[0], pointer(b), int(n) * 2)

proc shot(v: VARIANT): Shot =
  copyMem(addr result.bytes[0], addr v, 24)
  if v.vt == VT_BSTR:
    result.text.add unitsOf(v.bstrVal)
  let sa = arrayOf(v)
  if sa == nil:
    return
  result.hasArray = true
  result.header =
    (sa.cDims, sa.fFeatures, uint32(sa.cbElements), uint32(sa.cLocks), sa.pvData)
  let bounds = cast[ptr UncheckedArray[SAFEARRAYBOUND]](addr sa.rgsabound[0])
  for i in 0 ..< int(sa.cDims):
    result.bounds.add (uint32(bounds[i].cElements), int32(bounds[i].lLbound))
  let n = elementCount(sa)
  result.data = newSeq[byte](n * int(sa.cbElements))
  if result.data.len > 0:
    copyMem(addr result.data[0], sa.pvData, result.data.len)
  if (sa.fFeatures and FADF_VARIANT) != 0:
    let slots = cast[ptr UncheckedArray[VARIANT]](sa.pvData)
    for i in 0 ..< n:
      if slots[i].vt == VT_BSTR:
        result.text.add unitsOf(slots[i].bstrVal)

proc `==`(a, b: Shot): bool =
  a.bytes == b.bytes and a.hasArray == b.hasArray and a.header == b.header and
    a.bounds == b.bounds and a.data == b.data and a.text == b.text

proc numbersOf(v: VARIANT): seq[float64] =
  ## The numbers of the Double array `v` holds, or none.
  result = @[]
  let sa = arrayOf(v)
  if sa != nil and (v.vt and VT_TYPEMASK) == VT_R8:
    let nums = cast[ptr UncheckedArray[float64]](sa.pvData)
    for i in 0 ..< elementCount(sa):
      result.add nums[i]

proc textOf(v: VARIANT): string =
  if v.vt != VT_BSTR:
    return "<" & $int(v.vt) & ">"
  for u in unitsOf(v.bstrVal):
    result.add char(u)

# ---------------------------------------------------------------------------
# Scenarios: one stub call each, with fresh inputs
# ---------------------------------------------------------------------------

type
  Scenario = object
    name: string ## the export, the start of every failure text
    inputs: seq[Input]
    writeBack: set[0 .. 3] ## the inputs a successful call may change
    shared: bool ## one variable is passed for both write-back parameters
    call: proc(args: var seq[VARIANT], output: ptr VARIANT): int32

  Outcome = object
    status: int32
    text: string
    outVt: VARTYPE
    changed: set[0 .. 3] ## inputs not bit for bit as before
    leaked: seq[pointer] ## made and never freed, after the test freed its own
    owned: seq[seq[pointer]] ## what each input owned before the call
    problems: seq[string] ## double or unknown frees the ledger refused
    uses: array[OleCall, int]
    arrays: seq[ptr SAFEARRAY] ## the array each input holds after the call, or nil
    numbers: seq[seq[float64]] ## the numbers of each input's Double array after the call
    newArrays: seq[pointer] ## the arrays made during the call, in order

proc first(name: static string): auto =
  ## The scenario call of a stub that takes the first input.
  proc(a: var seq[VARIANT], o: ptr VARIANT): int32 =
    stub(name, Fn1)(addr a[0], o)

proc both(name: static string): auto =
  ## The scenario call of a stub that takes the first two inputs.
  proc(a: var seq[VARIANT], o: ptr VARIANT): int32 =
    stub(name, Fn2)(addr a[0], addr a[1], o)

proc twice(name: static string): auto =
  ## The scenario call of a stub that takes the first input for both of its parameters.
  proc(a: var seq[VARIANT], o: ptr VARIANT): int32 =
    stub(name, Fn2)(addr a[0], addr a[0], o)

proc callWords(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("words", FnN)(3, o)

proc callGrid(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("grid", FnRC)(2, 2, o)

proc callNumbers(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("numbers", FnN)(2, o)

proc callGreet(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("greet", Fn0)(o)

proc callBadWords(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("badWords", Fn0)(o)

proc callShout(a: var seq[VARIANT], o: ptr VARIANT): int32 =
  stub("shout", FnText)(cast[ptr uint16](a[0].bstrVal), o)

proc scenarios(): seq[Scenario] =
  @[
    Scenario(name: "sumList", inputs: @[doubles], call: first("sumList")),
    Scenario(name: "sumList", inputs: @[typedDoubles], call: first("sumList")),
    Scenario(name: "countCells", inputs: @[table], call: first("countCells")),
    Scenario(name: "words", call: callWords),
    Scenario(name: "grid", call: callGrid),
    Scenario(name: "numbers", call: callNumbers),
    Scenario(name: "greet", call: callGreet),
    Scenario(name: "shout", inputs: @[rawText], call: callShout),
    Scenario(name: "grow", inputs: @[texts], writeBack: {0}, call: first("grow")),
    Scenario(
      name: "scale", inputs: @[typedDoubles], writeBack: {0}, call: first("scale")
    ),
    Scenario(
      name: "scaleBoth",
      inputs: @[typedDoubles, typedDoubles],
      writeBack: {0, 1},
      call: both("scaleBoth"),
    ),
    # One variable passed for both write-back parameters (`scaleBoth a, a`).
    Scenario(
      name: "scaleBoth",
      inputs: @[typedDoubles, again],
      writeBack: {0, 1},
      shared: true,
      call: both("scaleBoth"),
    ),
    Scenario(
      name: "scaleBoth",
      inputs: @[undimmed, again],
      writeBack: {0, 1},
      shared: true,
      call: both("scaleBoth"),
    ),
    Scenario(
      name: "scaleBoth",
      inputs: @[doubles],
      writeBack: {0},
      shared: true,
      call: twice("scaleBoth"),
    ),
    Scenario(
      name: "growBoth",
      inputs: @[doubles, texts],
      writeBack: {0, 1},
      call: both("growBoth"),
    ),
    Scenario(
      name: "labelled", inputs: @[doubles], writeBack: {0}, call: first("labelled")
    ),
    Scenario(name: "tag", inputs: @[table], call: first("tag")),
    Scenario(name: "tag", inputs: @[oneText], call: first("tag")),
    Scenario(name: "half", inputs: @[typedDoubles], call: first("half")),
  ]

proc holdsLive(v: VARIANT): bool =
  ## False when the BSTR or array `v` holds was already freed.
  let sa = arrayOf(v)
  let p =
    if sa != nil:
      pointer(sa)
    elif v.vt == VT_BSTR:
      pointer(v.bstrVal)
    else:
      nil
  p == nil or ledger.getOrDefault(p, false)

proc run(sc: Scenario, faults: openArray[(OleCall, int)]): Outcome =
  ## Calls the scenario's stub once with fresh inputs and the given failures, then frees
  ## the inputs and the output as VBA would, through the ledger.
  ledger.clear()
  problems = @[]
  var args: seq[VARIANT] = @[]
  for i, kind in sc.inputs:
    args.add make(kind, i)
  var before: seq[Shot] = @[]
  for v in args:
    before.add shot(v)
    var owned: seq[pointer] = @[]
    if (v.vt and VT_BYREF) != 0:
      arrayOwns(arrayOf(v), owned)
    else:
      variantOwns(v, owned)
    result.owned.add owned
  var output: VARIANT
  resetFaults()
  for (call, nth) in faults:
    failOn(call, nth)
  newArrays = @[]
  result.status = sc.call(args, addr output)
  result.newArrays = newArrays
  for call in OleCall:
    result.uses[call] = uses(call)
  resetFaults()
  # A value freed while still held is reported before anything reads its contents.
  var held: seq[bool] = @[]
  for i, v in args:
    held.add holdsLive(v)
    if not held[i]:
      problems.add "input " & $i & " holds a value that was freed"
      result.changed.incl i
    elif shot(v) != before[i]:
      result.changed.incl i
  for i in 0 ..< args.len:
    result.arrays.add(
      if held[i]:
        arrayOf(args[i])
      else:
        nil
    )
    result.numbers.add(
      if held[i]:
        numbersOf(args[i])
      else:
        @[]
    )
  for i in 0 ..< args.len:
    if held[i]:
      unmake(args[i])
  if holdsLive(output):
    result.text = textOf(output)
    result.outVt = output.vt
    doAssert ledgerClear(addr output) == S_OK, "the test frees the output"
  else:
    problems.add "the output holds a value that was freed"
  for p, live in ledger:
    if live:
      result.leaked.add p
  result.problems = problems

proc same(a, b: seq[pointer]): bool =
  if a.len != b.len:
    return false
  for p in a:
    if p notin b:
      return false
  true

calls.sysAllocStringLen = ledgerAlloc
calls.safeArrayCreate = ledgerCreate
calls.variantClear = ledgerClear
calls.safeArrayDestroy = ledgerDestroy

const messages: array[OleCall, seq[string]] = [
  ocSysAllocStringLen:
    @["the result could not be allocated", "the result text could not be allocated"],
  ocSafeArrayCreate: @["the result could not be allocated"],
  ocSafeArrayAccessData:
    @["the worksheet array could not be locked", "the result could not be allocated"],
  ocSafeArrayUnaccessData:
    @["the worksheet array could not be unlocked", "the result could not be unlocked"],
  ocSafeArrayDestroy: @[],
  ocVariantClear: @[],
  ocSafeArrayGetVartype: @["the worksheet array type does not match its contents"],
  ocSafeArrayGetDim: @["the worksheet array has 0 dimensions"],
  ocSafeArrayGetElemsize: @["the worksheet array element size is wrong"],
  ocSafeArrayGetLBound: @["the worksheet array bounds could not be read"],
  ocSafeArrayGetUBound: @["the worksheet array bounds could not be read"],
]

block everyUse:
  # Every use of every call a stub makes fails once, alone. A failure reports a failed
  # status with `<proc>: ` and the call's message, leaves every input bit for bit as it
  # was and frees all it made. Only a failed release may let the call succeed: clearing
  # the Empty output before a scalar is written (nothing to free), or freeing a replaced
  # value after every write-back has been swapped in (all of them changed, that one old
  # value leaked: nothing safe is left to do with it). With one variable passed for both
  # write-back parameters the second replaces the first's array, which may be that value.
  var cases = 0
  for sc in scenarios():
    let clean = run(sc, [])
    let context = sc.name & " " & $sc.inputs
    doAssert clean.status == 0 and clean.leaked.len == 0 and clean.problems.len == 0 and
      clean.changed == sc.writeBack, context & " without a failure: " & $clean
    for call in OleCall:
      for nth in 1 .. clean.uses[call]:
        let o = run(sc, [(call, nth)])
        let where =
          context & ", " & $call & " use " & $nth & " of " & $clean.uses[call] & ": " &
          $o.status & " " & o.text
        doAssert o.problems.len == 0, where & ": " & $o.problems
        inc cases
        if o.status == 0 and call in {ocVariantClear, ocSafeArrayDestroy}:
          if sc.writeBack == {}:
            doAssert o.leaked.len == 0 and o.changed == {}, where
          else:
            doAssert o.changed == sc.writeBack,
              where & ": every write-back is swapped in"
            var one = false
            for i in sc.writeBack:
              if same(o.leaked, o.owned[i]):
                one = true
            if sc.shared and o.leaked.len == 1 and o.leaked[0] in o.newArrays:
              one = true
            doAssert one, where & ": exactly one replaced value leaks"
        else:
          doAssert o.status in [1'i32, 2'i32], where
          doAssert o.text.startsWith(sc.name & ": "), where
          var known = false
          for m in messages[call]:
            if o.text.endsWith(": " & m):
              known = true
          doAssert known, where
          doAssert o.changed == {}, where & ": inputs changed " & $o.changed
          doAssert o.leaked.len == 0, where & ": leaked " & $o.leaked.len
  doAssert cases > 150, "the sweep ran " & $cases & " failures"

proc only(name: string, inputs: seq[Input]): Scenario =
  for sc in scenarios():
    if sc.name == name and sc.inputs == inputs:
      return sc
  doAssert false, "no scenario " & name

# Nim 2.2.0 does not fit a set literal of numbers to `set[0 .. 3]` in a call.
const
  firstInput: set[0 .. 3] = {0}
  bothInputs: set[0 .. 3] = {0, 1}

proc expect(
    sc: Scenario,
    faults: openArray[(OleCall, int)],
    status: int32,
    text: string,
    leaks = 0,
    changed: set[0 .. 3] = {},
) =
  let o = run(sc, faults)
  let where = sc.name & " " & $faults & ": " & $o.status & " " & o.text
  doAssert o.status == status and o.text == text, where
  doAssert o.leaked.len == leaks, where & ": leaked " & $o.leaked.len
  doAssert o.changed == changed, where & ": changed " & $o.changed
  doAssert o.problems.len == 0, where & ": " & $o.problems

block textConversions:
  # The text conversions are the library's own (decodeUtf16, toBstr): they fail on the
  # text itself, never on Windows; their one Windows call is SysAllocStringLen, below.
  expect(
    Scenario(name: "shout", inputs: @[oddText], call: callShout),
    [],
    1,
    "shout: parameter 's' is not UTF-16 text (odd byte length)",
  )
  expect(
    Scenario(name: "countCells", inputs: @[surrogate], call: first("countCells")),
    [],
    1,
    "countCells: t: row 2, column 1 holds text that is not valid Unicode",
  )
  expect(
    Scenario(name: "tag", inputs: @[surrogate], call: first("tag")),
    [],
    1,
    "tag: c: row 2, column 1 holds text that is not valid Unicode",
  )
  # The second of three texts is not UTF-8: the first one made and the array are freed.
  expect(
    Scenario(name: "badWords", call: callBadWords),
    [],
    2,
    "badWords: row 1, column 2 holds text that is not valid UTF-8",
  )

block allocations:
  let words = only("words", @[])
  for nth in 1 .. 3: # the first, a middle and the last element
    expect(
      words, [(ocSysAllocStringLen, nth)], 2, "words: the result could not be allocated"
    )
  for nth in 1 .. 4:
    expect(
      only("grid", @[]),
      [(ocSysAllocStringLen, nth)],
      2,
      "grid: the result could not be allocated",
    )
  expect(
    only("greet", @[]),
    [(ocSysAllocStringLen, 1)],
    2,
    "greet: the result text could not be allocated",
  )
  expect(words, [(ocSafeArrayCreate, 1)], 2, "words: the result could not be allocated")
  expect(
    only("grid", @[]),
    [(ocSafeArrayCreate, 1)],
    2,
    "grid: the result could not be allocated",
  )
  expect(
    only("tag", @[table]),
    [(ocSafeArrayCreate, 1)],
    2,
    "tag: the result could not be allocated",
  )
  for nth in [1, 2, 4]: # the elements of a map's result
    expect(
      only("tag", @[table]),
      [(ocSysAllocStringLen, nth)],
      2,
      "tag: the result could not be allocated",
    )
  for nth in 1 .. 4:
    expect(
      only("grow", @[texts]),
      [(ocSysAllocStringLen, nth)],
      2,
      "grow: xs: the result could not be allocated",
    )
  # No text for the message either: the output stays Empty, the status still says it.
  let o = run(only("numbers", @[]), [(ocSafeArrayCreate, 1), (ocSysAllocStringLen, 1)])
  doAssert o.status == 2 and o.outVt == VT_EMPTY and o.leaked.len == 0, $o

block locks:
  let sumList = only("sumList", @[doubles])
  expect(
    sumList,
    [(ocSafeArrayAccessData, 1)],
    1,
    "sumList: xs: the worksheet array could not be locked",
  )
  expect(
    sumList,
    [(ocSafeArrayUnaccessData, 1)],
    1,
    "sumList: xs: the worksheet array could not be unlocked",
  )
  expect(
    only("numbers", @[]),
    [(ocSafeArrayAccessData, 1)],
    2,
    "numbers: the result could not be allocated",
  )
  expect(
    only("numbers", @[]),
    [(ocSafeArrayUnaccessData, 1)],
    2,
    "numbers: the result could not be unlocked",
  )
  expect(
    only("words", @[]),
    [(ocSafeArrayUnaccessData, 1)],
    2,
    "words: the result could not be unlocked",
  )
  let tag = only("tag", @[table])
  # A map unlocks its result inside the borrow of its input, so the result's comes first.
  expect(
    tag, [(ocSafeArrayUnaccessData, 1)], 2, "tag: the result could not be unlocked"
  )
  expect(
    tag,
    [(ocSafeArrayUnaccessData, 2)],
    1,
    "tag: c: the worksheet array could not be unlocked",
  )
  expect(tag, [(ocSafeArrayAccessData, 2)], 2, "tag: the result could not be allocated")
  let grow = only("grow", @[texts])
  expect(
    grow,
    [(ocSafeArrayUnaccessData, 1)],
    1,
    "grow: xs: the worksheet array could not be unlocked",
  )
  expect(
    grow,
    [(ocSafeArrayUnaccessData, 2)],
    2,
    "grow: xs: the result could not be unlocked",
  )

block firstFailureWins:
  # An unlock that fails after the read or the write has already failed does not replace
  # that failure's message.
  expect(
    Scenario(name: "countCells", inputs: @[surrogate], call: first("countCells")),
    [(ocSafeArrayUnaccessData, 1)],
    1,
    "countCells: t: row 2, column 1 holds text that is not valid Unicode",
  )
  expect(
    only("words", @[]),
    [(ocSysAllocStringLen, 2), (ocSafeArrayUnaccessData, 1)],
    2,
    "words: the result could not be allocated",
  )
  expect(
    only("grid", @[]),
    [(ocSysAllocStringLen, 2), (ocSafeArrayUnaccessData, 1)],
    2,
    "grid: the result could not be allocated",
  )
  expect(
    only("tag", @[table]),
    [(ocSysAllocStringLen, 2), (ocSafeArrayUnaccessData, 1)],
    2,
    "tag: the result could not be allocated",
  )

proc identity(c: Cell): Cell =
  c

block mapLeavesResultEmpty:
  # mapCells itself, not through a stub (whose failure clears the output anyway): when the
  # input's unlock fails after the result was built, the result is freed and `dest` Empty.
  ledger.clear()
  problems = @[]
  var input = make(table, 0)
  var dest: VARIANT
  resetFaults()
  failOn(ocSafeArrayUnaccessData, 2)
  var message = ""
  try:
    mapCells(addr input, addr dest, identity)
  except MarshalError as e:
    message = e.msg
  resetFaults()
  doAssert message == "the worksheet array could not be unlocked", message
  doAssert dest.vt == VT_EMPTY, "dest is left as it arrived"
  unmake(input)
  doAssert alive() == 0 and problems.len == 0, "the built result is freed: " & $alive()

proc failOnFive(x: float64): float64 =
  if x == 5:
    raise newException(ValueError, "five")
  x

block numberMapRestoresResult:
  ledger.clear()
  problems = @[]
  var input: VARIANT
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = fresh(VT_VARIANT, [3, 3])
  let slots = cast[ptr UncheckedArray[VARIANT]](input.parray.pvData)
  for i in 0 ..< 9:
    slots[i].vt = VT_R8
    slots[i].dblVal = float64(i + 1)
  let before = shot(input)
  var dest: VARIANT
  dest.wReserved1 = 123
  dest.dblVal = 9.25
  let original = shot(dest)
  var message = ""
  try:
    mapNumbers(addr input, addr dest, failOnFive)
  except ValueError as e:
    message = e.msg
  doAssert message == "row 2, column 2: five", message
  doAssert shot(dest) == original, "the result Variant is left as it arrived"
  doAssert shot(input) == before, "the input is unchanged and unlocked"
  unmake(input)
  doAssert alive() == 0 and problems.len == 0,
    "the partial result is freed: " & $alive()

block releases:
  # VariantClear failing while a half-built result is released: nothing else can free it,
  # so the array and the first text leak; the output is Empty and the call failed.
  expect(
    only("words", @[]),
    [(ocSysAllocStringLen, 2), (ocVariantClear, 1)],
    2,
    "words: the result could not be allocated",
    leaks = 2,
  )
  # ... while a prepared write-back is dropped because the next one failed: it leaks.
  expect(
    only("growBoth", @[doubles, texts]),
    [(ocSafeArrayCreate, 2), (ocVariantClear, 3)],
    2,
    "growBoth: b: the result could not be allocated",
    leaks = 1,
  )
  # ... while the stub clears a result it had written, to report a failed write-back: the
  # result leaks and the output holds the message.
  expect(
    only("labelled", @[doubles]),
    [(ocSafeArrayCreate, 2), (ocVariantClear, 2)],
    2,
    "labelled: xs: the result could not be allocated",
    leaks = 4,
  )
  # ... while the replaced value of a var parameter is freed: the new value is in and the
  # call succeeded; the old value (an array and three texts) leaks.
  expect(
    only("grow", @[texts]),
    [(ocVariantClear, 1)],
    0,
    "<0>",
    leaks = 4,
    changed = firstInput,
  )
  expect(
    only("scale", @[typedDoubles]),
    [(ocSafeArrayDestroy, 1)],
    0,
    "<0>",
    leaks = 1,
    changed = firstInput,
  )

block severalWriteBacks:
  # D42: a failure in either write-back changes neither variable; once both are swapped
  # in, a failed release changes neither the outcome nor the other variable.
  let both = only("growBoth", @[doubles, texts])
  var leaks: seq[int] = @[]
  for nth in 1 .. 2:
    let o = run(both, [(ocVariantClear, nth)])
    doAssert o.status == 0 and o.changed == bothInputs,
      "growBoth VariantClear " & $nth & ": " & $o
    leaks.add o.leaked.len
  doAssert leaks == @[4, 1] or leaks == @[1, 4], "each old value leaks once: " & $leaks
  let scaleBoth = only("scaleBoth", @[typedDoubles, typedDoubles])
  let clean = run(scaleBoth, [])
  for nth in 1 .. clean.uses[ocSafeArrayGetVartype]:
    let o = run(scaleBoth, [(ocSafeArrayGetVartype, nth)])
    doAssert o.status != 0 and o.changed == {},
      "scaleBoth GetVartype " & $nth & ": " & $o

block oneHolder:
  # One variable passed for both write-back parameters (`scaleBoth a, a`): the last one
  # written wins, so the variable holds the array the second replacement built (made last)
  # with `b`'s value, three times the input.
  for inputs in [@[typedDoubles, again], @[undimmed, again], @[doubles]]:
    let o = run(only("scaleBoth", inputs), [])
    let want =
      if inputs[0] == undimmed:
        newSeq[float64]()
      else:
        @[3.0, 6.0, 9.0]
    for i in 0 ..< inputs.len:
      doAssert o.arrays[i] != nil and o.arrays[i] == o.newArrays[^1] and
        o.numbers[i] == want,
        "scaleBoth " & $inputs & ", input " & $i & ": " & $o.numbers[i]
