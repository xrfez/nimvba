## Under Wine: builds the worksheet guide's DLL as printed and calls each export
## through nimvbacheck, using the guide's table for inputs and expected results.
## Saw fail first: changing A3's mixed output from #N/A to 0 failed reviewPrices.
import std/[assertions, json, os, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/worksheet.md"
  page = staticRead(root & "/" & pageName)
  source = exampleBlocks(page, pageName, "nim", 1)[0]
  line = exampleBlocks(page, pageName, "sh", 1)[0]
  startName = "docs/guide/getting-started.md"
  config = exampleBlocks(staticRead(root & "/" & startName), startName, "nim", 3)[2]
  files = ["Prices.dll", "Prices.bas", "Prices.json"]
  codegen = staticRead(root & "/src/nimvba/codegen.nim")
  builtins = staticRead(root & "/src/nimvba/builtins.nim")

static:
  let dir = tempFolder("nimvba guide worksheet ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/prices.nim", source)
  doAssert line.splitWhitespace[0 .. 1] == @["nim", "c"], line
  let command =
    when crossBuild:
      writeFile(dir & "/config.nims", config)
      writeFile(dir & "/build.sh", guideScript(line))
      @["sh", "build.sh"]
    else:
      guideNim() & line.splitWhitespace[2 ..^ 1]
  let (log, code) = runIn(dir, command)
  doAssert code == 0, "worksheet guide build failed:\n" & log
  copyFiles(dir, outDir, files)

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
let dll = getAppDir() / files[0]

proc cell(text: string): JsonNode =
  ## Converts a displayed worksheet cell to nimvbacheck's JSON value.
  doAssert text.len > 0, "use Empty for a blank worksheet cell"
  case text
  of "Empty":
    result = newJNull()
  of "`#DIV/0!`":
    result = %*{"error": 2007}
  of "`#VALUE!`":
    result = %*{"error": 2015}
  of "`#N/A`":
    result = %*{"error": 2042}
  else:
    if text.startsWith("text `"):
      result = %text.split('`')[1]
    elif text[0] in Digits:
      result = %parseFloat(text)
    else:
      result = %text

block examples:
  var input, numeric, mixed = newJArray()
  let table = page.split("| Cell | Input |", 1)[1]
  for row in table.splitLines:
    if row.startsWith("| A"):
      let fields = row.split('|')
      input.add %*[cell(fields[2].strip)]
      numeric.add %*[cell(fields[3].strip)]
      mixed.add %*[cell(fields[4].strip)]
  doAssert input.len == 5, "expected five input rows in the worksheet guide"

  let args = getAppDir() / "args.json"
  for (name, value, expected) in [
    ("discountPrice", input[0][0], numeric[0][0]),
    ("discountPrices", input, numeric),
    ("reviewPrices", input, mixed),
  ]:
    writeFile(args, $(%*[value]))
    let outcome = runTool(tool, dll, "call", name, "@" & args)
    doAssert outcome.code == 0 and outcome.json["result"] == expected,
      name & " expected " & $expected & ": " & outcome.text

block guideMessages:
  let messages = readFile(dll.changeFileExt("bas")) & codegen & builtins
  for message in [
    "cannot be used in a cell: it is not marked vbaFormula",
    "Prices.dll is a 64-bit library and needs 64-bit Excel for Windows.", "ok, nimvba",
  ]:
    doAssert "`" & message & "`" in page, "Guide message changed: " & message
    doAssert message in messages, "Guide message missing from nimvba: " & message
