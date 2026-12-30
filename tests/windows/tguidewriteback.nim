## Under Wine: builds the guide's DLL as printed, checks the VBA and calls both exports.
## Saw fail first: changing the printed first result from 6 to 8 failed correctReadings.
import std/[assertions, dynlib, json, os, sequtils, strutils]
import winim/inc/objbase
import checkhelp, guidehelp, hostrun
from formhelp import
  crossBuild, openFixture, load, numberGrid, refToArray, keeps, expectFail, clear,
  Status

const
  pageName = "docs/guide/write-back.md"
  page = staticRead(root & "/" & pageName)
  source = exampleBlocks(page, pageName, "nim", 1)[0]
  line = exampleBlocks(page, pageName, "sh", 1)[0]
  usage = exampleBlocks(page, pageName, "vba", 1)[0]
  printed = exampleBlocks(page, pageName, "text", 1)[0].strip.splitLines
  startName = "docs/guide/getting-started.md"
  config = exampleBlocks(staticRead(root & "/" & startName), startName, "nim", 3)[2]
  files = ["Readings.dll", "Readings.bas", "Readings.json", "Readings_Usage.bas"]
  marshalSource = staticRead(root & "/src/nimvba/marshal.nim")
  builtins = staticRead(root & "/src/nimvba/builtins.nim")

static:
  let dir = tempFolder("nimvba guide write back ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/readings.nim", source)
  writeFile(dir & "/Readings_Usage.bas", usage)
  doAssert line.splitWhitespace[0 .. 1] == @["nim", "c"], line
  let command =
    when crossBuild:
      writeFile(dir & "/config.nims", config)
      writeFile(dir & "/build.sh", guideScript(line))
      @["sh", "build.sh"]
    else:
      guideNim() & line.splitWhitespace[2 .. ^1]
  let (log, code) = runIn(dir, command)
  doAssert code == 0, "write-back guide build failed:\n" & log
  copyFiles(dir, outDir, files)

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
let dll = getAppDir() / files[0]

proc numbers(text: string): seq[float64] =
  text.split(", ").mapIt(parseFloat(it))

proc column(text: string): seq[seq[float64]] =
  numbers(text).mapIt(@[it])

proc checkCall(name: string, args, expected: JsonNode) =
  let argsFile = getAppDir() / "args.json"
  writeFile(argsFile, $args)
  let outcome = runTool(tool, dll, "call", name, "@" & argsFile)
  doAssert outcome.code == 0 and outcome.json["writeBack"] == expected,
    name & " expected " & $expected & ": " & outcome.text

block guideExample:
  checkGuideUsage(tool, dll, getAppDir() / files[3])
  let
    before = column(printed[0].split(' ', 1)[1])
    after = column(printed[1].split(' ', 1)[1])
    both = printed[2].split(' ', 1)[1].split(" and ")
  checkCall("correctReadings", %*[before], %*{"values": after})
  checkCall(
    "correctBoth",
    %*[after, before],
    %*{"first": column(both[0]), "second": column(both[1])},
  )

block failedCall:
  # The CLI passes a plain Variant. The failing VBA call uses an Integer() by reference.
  type Two = proc(first, second, output: ptr VARIANT): Status {.stdcall.}
  let fixture = openFixture(dll, readFile(dll.changeFileExt("json")))
  defer:
    unloadLib(fixture.lib)
  let
    correctBoth = load[Two](fixture, "correctBoth")
    first = printed[2].split(' ', 1)[1].split(" and ")[0]
    still = printed[4].split(' ', 1)[1].split(" and ")
  var values = numberGrid(column(first))
  var bounds = SAFEARRAYBOUND(cElements: 2, lLbound: 1)
  var arrayPtr = SafeArrayCreate(VT_I2, 1, addr bounds)
  doAssert arrayPtr != nil
  defer:
    doAssert SafeArrayDestroy(arrayPtr) == 0
  var items: pointer
  doAssert SafeArrayAccessData(arrayPtr, addr items) == 0
  cast[ptr array[2, int16]](items)[] = [7'i16, 9]
  doAssert SafeArrayUnaccessData(arrayPtr) == 0
  var output: VARIANT
  var second = refToArray(arrayPtr, VT_I2)
  keeps(values, "first argument after the failed call"):
    keeps(second, "second argument after the failed call"):
      expectFail(
        correctBoth(addr values, addr second, addr output), output, 2, printed[3]
      )
  doAssert numbers(still[0]) == numbers(first) and numbers(still[1]) == @[7.0, 9.0],
    "wrong readings after the failed call: " & printed[4]
  clear(values)

block guideMessages:
  let sources = readFile(dll.changeFileExt("bas")) & marshalSource & builtins
  for message in [
    "ok, nimvba",
    "Readings.dll is a 64-bit library and needs 64-bit Excel for Windows.",
    "a typed array cannot hold this value; declare the variable As Variant",
    "a typed scalar cannot be replaced; declare the variable As Variant",
    "a fixed-size array cannot be replaced; declare it without bounds or As Variant",
    "the array is in use, for example by a For Each over it; call this after the loop",
  ]:
    doAssert "`" & message & "`" in page, "Guide message changed: " & message
    doAssert message in sources, "Guide message missing from nimvba: " & message
