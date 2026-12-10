## Under Wine: the acceptance kit's `Accept.dll` judges every shape of `got` Excel can
## produce and digests 200,000 x 96 numbers in time; the same Variant passed twice to `pair`
## ends as the second replacement; `AcceptNext.dll` answers `next` with the same symbols.
## Saw fail first: with `AcceptNext` built without `-d:acceptNext`, `next_version` failed.
import std/[assertions, dynlib, json, monotimes, os, strutils, times]
import winim/inc/[objbase, windef]
import nimvba/cell
import formhelp
import ../../examples/acceptance/rows

const
  acceptDll = buildFixture("../../examples/acceptance/accept.nim", "Accept", "--noMain")
  acceptJson = staticRead(outDir & "/Accept.json")
  nextDll = buildFixture("../../examples/acceptance/accept.nim", "AcceptNext",
    "--noMain -d:acceptNext")
  nextJson = staticRead(outDir & "/AcceptNext.json")

type
  Check = proc (id: ptr uint16; got: ptr VARIANT; folder: ptr uint16;
    rowSeconds, markSeconds: float64; r: Out): Status {.stdcall.}
  Digest = proc (id: ptr uint16; values: ptr VARIANT; r: Out): Status {.stdcall.}
  Pair = proc (a, b: ptr VARIANT; r: Out): Status {.stdcall.}
  NoArg = proc (r: Out): Status {.stdcall.}

let
  accept = openFixture(acceptDll, acceptJson)
  check = load[Check](accept, "check")
var r: VARIANT

proc judge(id: string; got: var VARIANT; folder = "C:\\Book"): seq[string] =
  ## `check` called as the runner calls it: two texts back, as a list.
  let bid = bstrOf(id)
  let bfolder = bstrOf(folder)
  doAssert check(cast[ptr uint16](bid), addr got, cast[ptr uint16](bfolder), 1.0, 0.0,
    addr r) == 0, "check " & id & ": " & (if r.vt == VT_BSTR: textOf(r) else: "")
  SysFreeString(bid)
  SysFreeString(bfolder)
  doAssert r.vt == (VT_ARRAY or VT_VARIANT) and dims(r) == @[2], "two texts, VARTYPE " & $r.vt
  let cells = cellsOf(r)
  clear(r)
  doAssert cells[0][0].kind == ckString and cells[0][1].kind == ckString
  @[cells[0][0].text, cells[0][1].text]

block shapes_of_got:
  # Check 7: every shape Excel puts into `got` crosses and is judged.
  var typed = doubles(10, 4, proc (r, c: int): float64 = float64(3 * (10 * (r + 1) + c + 1)))
  var held = typed.parray
  var typedArg = refToArray(held, VT_R8)
  keeps(typedArg, "a typed Double()"):
    doAssert judge("b-scale", typedArg) == @["ok", ""]
  var plain = doubles(10, 4, proc (r, c: int): float64 = float64(3 * (10 * (r + 1) + c + 1)))
  doAssert judge("c-scale", plain) == @["ok", ""]
  clear(plain)
  var table = grid(@[@[stringCell("numbers"), numberCell(40)],
    @[stringCell("rows"), numberCell(10)]])
  doAssert judge("b-summarize", table) == @["ok", ""]
  clear(table)
  var text = scalar(stringCell("hello, Jörg 😀"))
  doAssert judge("b-greet", text) == @["ok", ""]
  clear(text)
  var caught = scalar(stringCell("ERROR 20001 Gone: Gone.dll was not found beside this " &
    "workbook (C:\\Book\\Gone.dll). Copy it into that folder."))
  doAssert judge("i-missing", caught) == @["ok", ""]
  clear(caught)
  var errorValue = scalar(errorCell(0x800A07DF'i32))
  doAssert judge("c-greet-empty", errorValue) == @["ok", ""]
  var empty = scalar(emptyCell())
  let none = judge("c-greet", empty)
  doAssert none == @["FAIL", "row 1, column 1: got Empty, want \"hello, Jörg\""], $none
  var list = row(@[stringCell("Double()"), numberCell(0.25), numberCell(0.75)])
  doAssert judge("d-list", list) == @["ok", ""]
  clear(list)
  var longs = row(@[stringCell("Long()"), numberCell(1), numberCell(3)])
  doAssert judge("d-long-kept", longs, "C:\\Other") == @["ok", ""]
  clear(longs)
  # An unknown row is a FAIL, not a VBA error.
  var one = scalar(numberCell(1))
  doAssert judge("b-nothing", one) == @["FAIL", "no row named b-nothing"]
  doAssert SafeArrayDestroy(held) == 0

block digest_in_time:
  # Check 7: 200,000 x 96 numbers in a Double(), compared without building cells.
  let digest = load[Digest](accept, "digest")
  var values = doubles(BigRows, BigColumns, proc (r, c: int): float64 = bigValue(r + 1, c + 1))
  let id = bstrOf("z-read")
  let started = getMonoTime()
  doAssert digest(cast[ptr uint16](id), addr values, addr r) == 0
  let seconds = (getMonoTime() - started).inNanoseconds.float64 / 1e9
  doAssert sameCells(cellsOf(r), @[@[stringCell("digest"), stringCell("z-read"), stringCell("0"),
    stringCell("")]])
  clear(r)
  SysFreeString(id)
  clear(values)
  echo "digest of 200000 x 96: ", seconds.formatFloat(ffDecimal, 2), " s"
  doAssert seconds < 2, "digest took " & $seconds & " s"

block same_variant_twice:
  # Check 8 (D42): `Accept.pair v, v`. Both replacements are built from the caller's
  # values, then committed in order, so the second one stays (as tmarshal_write's
  # prepareThenCommit pins); no double free.
  let pair = load[Pair](accept, "pair")
  var v = numberGrid(@[@[11.0, 12.0], @[21.0, 22.0]])
  doAssert pair(addr v, addr v, addr r) == 0
  doAssert r.vt == VT_EMPTY
  doAssert sameCells(cellsOf(v), @[@[numberCell(110), numberCell(120)],
    @[numberCell(210), numberCell(220)]])
  doAssert judge("d-same", v) == @["ok", ""]
  clear(v)
  var inner = numberGrid(@[@[11.0, 12.0], @[21.0, 22.0]])
  var outer = refTo(inner)
  doAssert pair(addr outer, addr outer, addr r) == 0
  doAssert sameCells(cellsOf(inner), @[@[numberCell(110), numberCell(120)],
    @[numberCell(210), numberCell(220)]])
  clear(inner)

proc textCall(f: Fixture; name: string): string =
  doAssert load[NoArg](f, name)(addr r) == 0
  result = textOf(r)
  clear(r)

proc symbols(manifest: string): seq[string] =
  for e in parseJson(manifest)["exports"]:
    result.add e["name"].getStr & " " & e["symbol"].getStr

block next_version:
  # Check 11: the DLL copied over Accept.dll answers `next` through the same symbols.
  let next = openFixture(nextDll, nextJson)
  doAssert textCall(accept, "version") == "first"
  doAssert textCall(next, "version") == "next"
  doAssert symbols(acceptJson) == symbols(nextJson)
  for e in parseJson(acceptJson)["exports"]:
    doAssert next.lib.symAddr(e["symbol"].getStr) != nil, e["symbol"].getStr
  doAssert textCall(accept, "where").endsWith("\\Accept.dll"), textCall(accept, "where")
  doAssert textCall(next, "where").endsWith("\\AcceptNext.dll")
  doAssert textCall(accept, "kit").startsWith("commit unknown, built ")
