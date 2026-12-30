## Under Wine: builds both files from the values guide and checks its VBA against each module.
## Saw fail first: changing the printed sales total to 8 failed the sumSales comparison.
import std/[assertions, json, os, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/pass-values.md"
  page = staticRead(root & "/" & pageName)
  sources = exampleBlocks(page, pageName, "nim", 2)
  lines = exampleBlocks(page, pageName, "sh", 2)
  usages = exampleBlocks(page, pageName, "vba", 2)
  printed = exampleBlocks(page, pageName, "text", 2)
  startName = "docs/guide/getting-started.md"
  config = exampleBlocks(staticRead(root & "/" & startName), startName, "nim", 3)[2]

proc buildExample(i: int, source, name: string) {.compileTime.} =
  let dir = tempFolder("nimvba guide " & name & " ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/" & source, sources[i])
  let line = lines[i].splitWhitespace
  doAssert line[0 .. 1] == @["nim", "c"], lines[i]
  let command =
    when crossBuild:
      writeFile(dir & "/config.nims", config)
      writeFile(dir & "/build.sh", guideScript(lines[i]))
      @["sh", "build.sh"]
    else:
      guideNim() & line[2 .. ^1]
  let (log, code) = runIn(dir, command)
  doAssert code == 0, source & " guide build failed:\n" & log
  copyFiles(dir, outDir, [name & ".dll", name & ".bas", name & ".json"])
  writeFile(outDir & "/" & name & "_Usage.bas", usages[i])

static:
  buildExample(0, "sales.nim", "Sales")
  buildExample(1, "saledates.nim", "SaleDates")
  let dir = tempFolder("nimvba guide unsupported ")
  defer:
    removeFolder(dir)
  writeFile(
    dir & "/sales.nim", sources[0].replace("quantity: int32", "quantity: uint32")
  )
  let (log, code) = runIn(dir, guideNim() & @["--compileOnly", "sales.nim"])
  let message = "parameter 'quantity' has type uint32"
  doAssert code != 0 and message in log, log
  doAssert "`" & message & "`" in page, "Guide message missing or changed: " & message

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
let
  sales = getAppDir() / "Sales.dll"
  dates = getAppDir() / "SaleDates.dll"
  argsFile = getAppDir() / "args.json"

proc call(dll, name: string, args: JsonNode): Outcome =
  writeFile(argsFile, $args)
  runTool(tool, dll, "call", name, "@" & argsFile)

proc checkCall(dll, name: string, args, expected: JsonNode) =
  let outcome = call(dll, name, args)
  doAssert outcome.code == 0 and outcome.json["result"] == expected,
    name & " expected " & $expected & ": " & outcome.text

block salesExample:
  checkGuideUsage(tool, sales, sales.changeFileExt("") & "_Usage.bas")
  let output = printed[0].strip.splitLines
  checkCall(sales, "orderLabel", %*["Apples"], %output[0])
  checkCall(sales, "orderLabel", %*["Apples", 3], %output[1])
  checkCall(sales, "sumSales", %*[[[3], [4]]], %parseFloat(output[2]))
  checkCall(
    sales,
    "stockGrid",
    %*[],
    %*[[output[3], output[4]], [output[5], parseFloat(output[6])]],
  )

block datesExample:
  checkGuideUsage(tool, dates, dates.changeFileExt("") & "_Usage.bas")
  let output = printed[1].strip.splitLines
  for label in output[0 .. 1]:
    checkCall(dates, "saleDateLabel", %*[45658], %label)
  checkCall(dates, "newYearSerial", %*[], %parseFloat(output[2]))

block guideMessage:
  let outcome = call(sales, "sumSales", %*[[[3], ["text"]]])
  doAssert outcome.code == 1 and outcome.json["status"] == %1, outcome.text
  let message = outcome.json["error"].getStr
  doAssert "`" & message & "`" in page, "Guide message missing or changed: " & message
