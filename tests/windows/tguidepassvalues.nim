## Under Wine: builds both files from the values guide and checks its VBA against each module.
## Saw fail first: changing the printed sales total to 8 failed the sumSales comparison.
## Giving the array entry the byte position failed with "Guide message missing or changed", as
## did changing the byte, the single `Cell` message or `the value` on the page. Following a
## `distinct` list to its base in `crossing` failed `expectRefused`.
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

  # The page's `distinct` types, and results whose text is malformed.
  faultsSource = """
import nimvba
type
  Num = int32
  Amounts = seq[float64]
  Amount = distinct float64
  Label = distinct string
  Entry = distinct Cell

proc crossing(
    a: Num, b: Amounts, c: Amount, d: Label, e: Entry, f: seq[Amount], g: seq[seq[Entry]]
): Num {.vbaExport.} =
  a

proc badList(): seq[seq[string]] {.vbaExport.} =
  @[@["ok"], @["a\xFF"]]

proc badText(): string {.vbaExport.} =
  "a\xFF"

proc badCell(): Cell {.vbaExport.} =
  stringCell("a\xFF")
"""

proc buildDll(source, text, buildLine, name: string) {.compileTime.} =
  let dir = tempFolder("nimvba guide " & name & " ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/" & source, text)
  let line = buildLine.splitWhitespace
  doAssert line[0 .. 1] == @["nim", "c"], buildLine
  let command =
    when crossBuild:
      writeFile(dir & "/config.nims", config)
      writeFile(dir & "/build.sh", guideScript(buildLine))
      @["sh", "build.sh"]
    else:
      guideNim() & line[2 .. ^1]
  let (log, code) = runIn(dir, command)
  doAssert code == 0, source & " guide build failed:\n" & log
  copyFiles(dir, outDir, [name & ".dll", name & ".bas", name & ".json"])

proc buildExample(i: int, source, name: string) {.compileTime.} =
  buildDll(source, sources[i], lines[i], name)
  writeFile(outDir & "/" & name & "_Usage.bas", usages[i])

proc expectRefused(name, text, message: string) {.compileTime.} =
  # `name` differs for each call: the compiler answers an identical command from its cache.
  let dir = tempFolder("nimvba guide " & name & " ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/" & name & ".nim", text)
  let (log, code) = runIn(dir, guideNim() & @["--compileOnly", name & ".nim"])
  doAssert code != 0 and message in log, log

static:
  buildExample(0, "sales.nim", "Sales")
  buildExample(1, "saledates.nim", "SaleDates")
  buildDll(
    "faults.nim", faultsSource, "nim c --app:lib -d:release -o:Faults.dll faults.nim",
    "Faults",
  )
  for (name, list) in {"list": "seq[float64]", "table": "seq[seq[float64]]"}:
    expectRefused(
      name,
      "import nimvba\ntype Amounts = distinct " & list &
        "\nproc total(amounts: Amounts) {.vbaExport.} = discard\n",
      "parameter 'amounts' has type Amounts",
    )
  let message = "parameter 'quantity' has type uint32"
  expectRefused(
    "unsupported", sources[0].replace("quantity: int32", "quantity: uint32"), message
  )
  doAssert "`" & message & "`" in page, "Guide message missing or changed: " & message

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
let
  sales = getAppDir() / "Sales.dll"
  dates = getAppDir() / "SaleDates.dll"
  faults = getAppDir() / "Faults.dll"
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

proc checkError(
    dll, name: string, args: JsonNode, status: int, prefix, message: string
) =
  ## The call's whole error is `prefix` and `message`, and the page quotes `message`.
  let outcome = call(dll, name, args)
  doAssert outcome.code == 1 and outcome.json["status"] == %status, outcome.text
  doAssert outcome.json["error"] == %(prefix & message), outcome.text
  doAssert "`" & message & "`" in page, "Guide message missing or changed: " & message

block guideMessages:
  checkError(
    sales,
    "sumSales",
    %*[[[3], ["text"]]],
    1,
    "",
    "sumSales: values: row 2, column 1 holds text, expected a number",
  )
  let single = call(sales, "sumSales", %*["text"])
  doAssert single.json["error"] ==
    %"sumSales: values: the value holds text, expected a number", single.text
  doAssert "`the value`" in page, "Guide message missing or changed: the value"
  checkError(
    faults,
    "badList",
    %*[],
    2,
    "badList: ",
    "row 2, column 1 holds text that is not valid UTF-8",
  )
  checkError(
    faults,
    "badText",
    %*[],
    2,
    "badText: ",
    "the result is not valid UTF-8 text (byte 2)",
  )
  checkError(faults, "badCell", %*[], 2, "badCell: ", "text is not valid UTF-8")
