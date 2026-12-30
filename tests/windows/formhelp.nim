## Shared by the export-form tests: builds a fixture DLL at compile time, finds its stubs
## through the manifest written beside it, builds caller Variants and snapshots them.
import std/[assertions, compilesettings, dynlib, json, os, strutils, unicode]
import winim/inc/[objbase, windef]
import nimvba/cell

proc parent(path: string): string =
  ## The directory of `path` with either separator: at compile time the os module uses the
  ## target's separator, not the host's.
  path[0 ..< max(path.rfind('/'), path.rfind('\\'))]

const
  root* = currentSourcePath().parent.parent.parent
  outDir* = querySetting(SingleValueSetting.outDir)
  crossBuild* = "--os:windows" in querySetting(SingleValueSetting.commandLine)

proc buildFixture*(source, name, flags: string, dir = outDir): string {.compileTime.} =
  ## Builds `source`, a path relative to `tests/windows/` or an absolute one, as
  ## `<dir>/<name>.dll` and returns the DLL's file name; the build writes `<name>.bas` and
  ## `<name>.json` beside it.
  let nim = quoteShell(getCurrentCompilerExe())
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
    quoteShell(dir & "/" & name & "-cache") & " -o:" &
    quoteShell(dir & "/" & name & ".dll") & " " &
    quoteShell(
      if source.isAbsolute:
        source
      else:
        root & "/tests/windows/" & source
    )
  let (output, code) = gorgeEx(cmd)
  doAssert code == 0, "fixture build failed:\n" & cmd & "\n" & output
  name & ".dll"

type
  Status* = int32
  Out* = ptr VARIANT
  Fixture* = object
    lib*: LibHandle
    manifest*: JsonNode

proc openFixture*(dll, manifestText: string): Fixture =
  result = Fixture(lib: loadLib(dll), manifest: parseJson(manifestText))
  doAssert result.lib != nil, "load " & dll

proc entry*(f: Fixture, name: string): JsonNode =
  ## The manifest entry of the export `name`.
  for e in f.manifest["exports"]:
    if e["name"].getStr == name:
      return e
  doAssert false, "the manifest lists " & name

proc load*[T](f: Fixture, name: string): T =
  ## The stub of the export `name`, found by the symbol its manifest entry names.
  let symbol = f.entry(name)["symbol"].getStr
  let p = f.lib.symAddr(symbol)
  doAssert p != nil, "the library exports " & symbol
  cast[T](p)

# ---------------------------------------------------------------------------
# Caller values
# ---------------------------------------------------------------------------

proc clear*(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear"

proc unitsOf*(s: string): seq[uint16] =
  ## UTF-16 of `s`, independent of the library's converter.
  for r in s.runes:
    let cp = int(r)
    if cp >= 0x10000:
      result.add uint16(0xD800 + ((cp - 0x10000) shr 10))
      result.add uint16(0xDC00 + ((cp - 0x10000) and 0x3FF))
    else:
      result.add uint16(cp)

proc bstrOf*(s: string): BSTR =
  let units = unitsOf(s)
  result = SysAllocStringLen(
    if units.len > 0:
      addr units[0]
    else:
      nil,
    UINT(units.len),
  )
  doAssert pointer(result) != nil

proc put*(slot: ptr VARIANT, c: Cell) =
  ## Writes `c` into an Empty Variant.
  case c.kind
  of ckEmpty:
    slot[].vt = VT_EMPTY
  of ckNumber:
    slot[].vt = VT_R8
    slot[].dblVal = c.number
  of ckBoolean:
    slot[].vt = VT_BOOL
    slot[].boolVal = if c.boolean: VARIANT_TRUE else: VARIANT_FALSE
  of ckString:
    slot[].vt = VT_BSTR
    slot[].bstrVal = bstrOf(c.text)
  of ckError:
    slot[].vt = VT_ERROR
    slot[].scode = c.errorCode

proc scalar*(c: Cell): VARIANT =
  put(addr result, c)

proc grid*(cells: seq[seq[Cell]], lo = 1'i32): VARIANT =
  ## A two-dimensional array of Variants, `cells[r][c]` at (lo + r, lo + c).
  let rows = cells.len
  let cols =
    if rows > 0:
      cells[0].len
    else:
      0
  var bounds = [
    SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: lo),
    SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: lo),
  ]
  result.vt = VT_ARRAY or VT_VARIANT
  result.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert result.parray != nil
  var data: pointer
  doAssert SafeArrayAccessData(result.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[VARIANT]](data)
  for r in 0 ..< rows:
    for c in 0 ..< cols:
      put(addr slots[c * rows + r], cells[r][c])
  doAssert SafeArrayUnaccessData(result.parray) == 0

proc row*(cells: seq[Cell], lo = 1'i32): VARIANT =
  ## A one-dimensional array of Variants.
  var bounds = [SAFEARRAYBOUND(cElements: ULONG(cells.len), lLbound: lo)]
  result.vt = VT_ARRAY or VT_VARIANT
  result.parray = SafeArrayCreate(VT_VARIANT, 1, addr bounds[0])
  doAssert result.parray != nil
  var data: pointer
  doAssert SafeArrayAccessData(result.parray, addr data) == 0
  let slots = cast[ptr UncheckedArray[VARIANT]](data)
  for i, c in cells:
    put(addr slots[i], c)
  doAssert SafeArrayUnaccessData(result.parray) == 0

proc doubles*(rows, cols: int, value: proc(r, c: int): float64): VARIANT =
  ## A two-dimensional `Double()` array, as `Dim a() As Double` holds it.
  var bounds = [
    SAFEARRAYBOUND(cElements: ULONG(rows), lLbound: 1),
    SAFEARRAYBOUND(cElements: ULONG(cols), lLbound: 1),
  ]
  result.vt = VT_ARRAY or VT_R8
  result.parray = SafeArrayCreate(VT_R8, 2, addr bounds[0])
  doAssert result.parray != nil
  var data: pointer
  doAssert SafeArrayAccessData(result.parray, addr data) == 0
  let nums = cast[ptr UncheckedArray[float64]](data)
  for c in 0 ..< cols:
    for r in 0 ..< rows:
      nums[c * rows + r] = value(r, c)
  doAssert SafeArrayUnaccessData(result.parray) == 0

proc numberGrid*(rows: seq[seq[float64]]): VARIANT =
  var cells: seq[seq[Cell]]
  for r in rows:
    var line: seq[Cell]
    for x in r:
      line.add numberCell(x)
    cells.add line
  grid(cells)

proc refTo*(inner: var VARIANT): VARIANT =
  ## What VBA passes for a Variant variable `ByRef` inside another Variant.
  result.vt = VT_BYREF or VT_VARIANT
  result.pvarVal = addr inner

proc refToArray*(arr: var ptr SAFEARRAY, elem: VARTYPE): VARIANT =
  ## What VBA passes for a typed array variable (`Dim a() As Double`).
  result.vt = VT_BYREF or VT_ARRAY or elem
  result.pparray = addr arr

# ---------------------------------------------------------------------------
# Reading results
# ---------------------------------------------------------------------------

proc textOf*(v: VARIANT): string =
  doAssert v.vt == VT_BSTR, "a text result, got VARTYPE " & $v.vt
  let data = cast[ptr UncheckedArray[uint16]](v.bstrVal)
  var units: seq[uint16]
  for i in 0 ..< int(SysStringLen(v.bstrVal)):
    units.add data[i]
  var i = 0
  while i < units.len:
    let u = int(units[i])
    if u in 0xD800 .. 0xDBFF and i + 1 < units.len:
      result.add Rune(0x10000 + ((u - 0xD800) shl 10) + (int(units[i + 1]) - 0xDC00))
      i += 2
    else:
      result.add Rune(u)
      inc i

proc expectFail*(status: Status, r: var VARIANT, code: Status, message: string) =
  ## The call failed with `code` and `r` holds exactly `message`, then `r` is cleared.
  let text =
    if r.vt == VT_BSTR:
      textOf(r)
    else:
      "<VARTYPE " & $r.vt & ">"
  doAssert status == code, "status " & $status & ", expected " & $code & ": " & text
  doAssert text == message, "message '" & text & "', expected '" & message & "'"
  clear(r)

proc cellOf*(v: VARIANT): Cell =
  case v.vt
  of VT_EMPTY:
    emptyCell()
  of VT_R8:
    numberCell(v.dblVal)
  of VT_BOOL:
    booleanCell(v.boolVal != VARIANT_FALSE)
  of VT_BSTR:
    stringCell(textOf(v))
  of VT_ERROR:
    errorCell(v.scode)
  else:
    doAssert false, "an unexpected VARTYPE " & $v.vt
    emptyCell()

proc dims*(v: VARIANT): seq[int] =
  ## The element count of each dimension of the array in `v`; each lower bound must be 1.
  doAssert (v.vt and VT_ARRAY) != 0, "an array, got VARTYPE " & $v.vt
  let sa = v.parray
  for d in 1 .. int(SafeArrayGetDim(sa)):
    var lo, hi: LONG
    doAssert SafeArrayGetLBound(sa, UINT(d), addr lo) == 0
    doAssert SafeArrayGetUBound(sa, UINT(d), addr hi) == 0
    doAssert lo == 1, "a 1-based result"
    result.add int(hi - lo + 1)

proc cellsOf*(v: VARIANT): seq[seq[Cell]] =
  ## The cells of a one- (one row) or two-dimensional array of Variants or Doubles.
  let d = dims(v)
  let rows =
    if d.len == 1:
      1
    else:
      d[0]
  let cols =
    if d.len == 1:
      d[0]
    else:
      d[1]
  let elem = VARTYPE(v.vt and not VT_ARRAY.uint16)
  var data: pointer
  doAssert SafeArrayAccessData(v.parray, addr data) == 0
  for r in 0 ..< rows:
    var line: seq[Cell]
    for c in 0 ..< cols:
      let i = c * rows + r
      if elem == VT_R8:
        line.add numberCell(cast[ptr UncheckedArray[float64]](data)[i])
      else:
        doAssert elem == VT_VARIANT, "VARTYPE " & $v.vt
        line.add cellOf(cast[ptr UncheckedArray[VARIANT]](data)[i])
    result.add line
  doAssert SafeArrayUnaccessData(v.parray) == 0

proc sameCell*(a, b: Cell): bool =
  if a.kind != b.kind:
    return false
  case a.kind
  of ckEmpty:
    true
  of ckNumber:
    a.number == b.number or (a.number != a.number and b.number != b.number)
  of ckBoolean:
    a.boolean == b.boolean
  of ckString:
    a.text == b.text
  of ckError:
    a.errorCode == b.errorCode

proc sameCells*(a, b: seq[seq[Cell]]): bool =
  if a.len != b.len:
    return false
  for r in 0 ..< a.len:
    if a[r].len != b[r].len:
      return false
    for c in 0 ..< a[r].len:
      if not sameCell(a[r][c], b[r][c]):
        return false
  true

# ---------------------------------------------------------------------------
# Snapshots: the caller's Variant, its array and the array's bytes
# ---------------------------------------------------------------------------

type Shot* = object
  bytes: array[24, byte]
  sa: ptr SAFEARRAY
  header: array[24, byte] ## the SAFEARRAY descriptor without its bounds
  locks: uint32
  data: seq[byte]
  texts: seq[seq[uint16]] ## the text of each BSTR element, in order

proc arrayOf(v: VARIANT): ptr SAFEARRAY =
  if (v.vt and VT_ARRAY) == 0:
    return nil
  if (v.vt and VT_BYREF) != 0:
    return (if v.pparray == nil: nil else: v.pparray[])
  v.parray

proc shot*(v: VARIANT): Shot =
  copyMem(addr result.bytes[0], addr v, 24)
  let sa = arrayOf(v)
  result.sa = sa
  if sa == nil:
    return
  copyMem(addr result.header[0], sa, 24)
  result.locks = uint32(sa.cLocks)
  var count = 1
  for i in 1 .. int(sa.cDims):
    var lo, hi: LONG
    doAssert SafeArrayGetLBound(sa, UINT(i), addr lo) == 0
    doAssert SafeArrayGetUBound(sa, UINT(i), addr hi) == 0
    count *= max(0, int(hi - lo + 1))
  let n = count * int(sa.cbElements)
  if n > 0:
    result.data = newSeq[byte](n)
    copyMem(addr result.data[0], sa.pvData, n)
    if int(sa.cbElements) == sizeof(VARIANT):
      let slots = cast[ptr UncheckedArray[VARIANT]](sa.pvData)
      for i in 0 ..< count:
        if slots[i].vt == VT_BSTR:
          let b = slots[i].bstrVal
          var units: seq[uint16]
          for k in 0 ..< int(SysStringLen(b)):
            units.add cast[ptr UncheckedArray[uint16]](b)[k]
          result.texts.add units

proc same*(before, after: Shot, context: string) =
  doAssert before.bytes == after.bytes, context & ": the Variant changed"
  doAssert before.sa == after.sa, context & ": the array changed"
  doAssert before.header == after.header, context & ": the array descriptor changed"
  doAssert before.locks == after.locks, context & ": the lock count changed"
  doAssert before.data == after.data, context & ": the array's elements changed"
  doAssert before.texts == after.texts, context & ": a text element changed"

template keeps*(v: VARIANT, context: string, body: untyped) =
  ## `body` leaves `v`, its array, the array's bytes and its texts bit-identical.
  block:
    let before = shot(v)
    body
    same(before, shot(v), context)
