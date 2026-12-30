## Under Wine: docs/guide/check-dll.md, its files and command lines read out of the page and
## run as printed, on the first guide's `mytool.nim` and `config.nims`; each printed answer is
## compared with the page's. On Linux the `sh` lines run, on Windows the `bat` lines, and
## each `sh` line that runs the tool must be the `bat` line after `wine `. The quoted messages
## are looked up in the tool's and the library's sources.
## Saw fail first, one change each to the page:
## - `"result":4}` made `"result":5}`: "answer 2 differs".
## - `wine-10.0` made `Wine 10.0`: "wine --version printed `wine-8.0 ...".
## - `wine ./nimvbacheck.exe` in the `sh` call line: "no sh block".
## - "did not load" made "did not open" in a quoted message: "quoted messages: ...".
import std/[assertions, json, os, sequtils, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/check-dll.md"
  page = staticRead(root & "/" & pageName).replace("\r\n", "\n")
  startName = "docs/guide/getting-started.md"
  start = staticRead(root & "/" & startName).replace("\r\n", "\n")
  sources =
    staticRead(root & "/tools/nimvbacheck.nim") &
    staticRead(root & "/tools/nimvbacheck/variantjson.nim") &
    staticRead(root & "/tools/nimvbacheck/pe.nim") &
    staticRead(root & "/src/nimvba/codegen.nim")

proc script(dir, line: string): tuple[output: string, exitCode: int] {.compileTime.} =
  ## Runs one line of the page in `dir`, keeping only what it prints on standard output.
  when crossBuild:
    writeFile(dir & "/line.sh", line)
    runIn(dir, ["sh", "-c", "sh line.sh 2>stderr.txt"], ["WINEDEBUG=-all"])
  else:
    writeFile(dir & "/line.bat", "@echo off\r\n" & line.strip & "\r\n")
    runIn(dir, ["cmd", "/c", "line.bat 2>stderr.txt"])

proc runPage() {.compileTime.} =
  let
    nimBlocks = exampleBlocks(page, pageName, "nim", 2)
    sh = exampleBlocks(page, pageName, "sh", 6)
    bat = exampleBlocks(page, pageName, "bat", 4)
    texts = exampleBlocks(page, pageName, "text", 2)
    jsons = exampleBlocks(page, pageName, "json", 5)
    vba = exampleBlocks(page, pageName, "vba", 2)
    first = exampleBlocks(start, startName, "nim", 3)
    dir = tempFolder("nimvba guide check ")

  # The two ways to build the tool, then the program the page says they write.
  when crossBuild:
    doAssert sh[2] == "wine --version\n" and sh[3] == "nim winCheck\n", $sh
    let (version, ran) = script(dir, sh[2])
    # The page's line, the version in it aside.
    let
      shown = page.split("It prints a line like `")[1].split('`')[0]
      prefix = shown.strip(leading = false, chars = Digits + {'.'})
      printed = version.strip
    doAssert ran == 0 and printed.startsWith(prefix) and
      printed.substr(prefix.len, prefix.len)[0] in Digits,
      "wine --version printed `" & printed & "`, the page says `" & shown & "`"
    let built = runIn(root, ["sh", "-c", sh[3]])
  else:
    let built = runIn(root, ["cmd", "/c", bat[1].strip])
  doAssert built.exitCode == 0, "the tool did not build:\n" & built.output
  copyFiles(root & "/bin", dir, ["nimvbacheck.exe"])

  proc buildDll(source: string) =
    writeFile(dir & "/mytool.nim", source)
    writeFile(dir & "/config.nims", first[2])
    let line = exampleBlocks(start, startName, "sh", 1)[0]
    when crossBuild:
      writeFile(dir & "/build.sh", guideScript(line))
      let (log, code) = runIn(dir, ["sh", "build.sh"])
    else:
      let (log, code) = runIn(dir, guideNim() & line.splitWhitespace[2 .. ^1])
    doAssert code == 0, "build failed:\n" & log

  proc answers(number: int, command: int, expected: int) =
    ## Runs the page's call or check line number `command` of `bat` and compares what it
    ## prints with JSON block `number`.
    let batLine = bat[command]
    let line =
      when crossBuild:
        let printed = "wine " & batLine
        doAssert printed in sh, "no sh block `" & printed.strip & "`"
        printed
      else:
        batLine
    let (output, code) = script(dir, line)
    # On Windows `echo` ends its line in CRLF.
    let got = output.replace("\\r\\n", "\\n").strip
    doAssert code == expected and parseJson(got) == parseJson(jsons[number]),
      "answer " & $(number + 1) & " differs, exit " & $code & ":\n" & got

  writeFile(dir & "/trymytool.nim", nimBlocks[0])
  writeFile(dir & "/args.json", jsons[0])
  writeFile(dir & "/Mine.bas", vba[0])
  writeFile(dir & "/Bad.bas", vba[1])
  writeFile(dir & "/mytool.nim", first[1])
  let (said, tried) = runIn(dir, guideNim() & @["-r", "trymytool.nim"])
  doAssert sh[0] == "nim c -r trymytool.nim\n" and tried == 0 and
    said.strip.splitLines[^1] == texts[0].strip, "trymytool.nim printed:\n" & said

  buildDll(first[1])
  answers(1, 0, 0)
  answers(3, 2, 0)
  answers(4, 3, 1)
  buildDll(nimBlocks[1])
  answers(2, 0, 1)
  removeFolder(dir)

static:
  runPage()

block quoted:
  # A quoted message is one code span that is a whole line of "If it does not work"; `…`
  # stands for what is filled in. Beside each are the words the tool's sources build it from.
  const expected = {
    "nimvbacheck could not start its child process: error …":
      @["nimvbacheck could not start its child process: error "],
    "… is not a Windows DLL: it does not start with the MZ header":
      @["\" is \"", "not a Windows DLL: it does not start with the MZ header"],
    "… cannot read the DLL (…)": @[": cannot read the ", "\"DLL\""],
    "… did not load: error …": @[" did not load: error "],
    "… has no export …; it lists …": @[" has no export ", "; it lists "],
    "… takes 2 arguments (a, b), got 1 …":
      @["\"takes \"", "\" arguments (\"", "\", got \""],
    "… expected text (String) or null, got 5 …":
      @["\"text (String) or null\"", ": expected ", ", got "],
    "… is not declared in …": @[" is not declared in "],
    "…: the module is stale, import the generated MyTool.bas again":
      @[": the module is stale, import the generated "],
    "no result within 60 s: the command was stopped":
      @["no result within ", " s: the command was stopped"],
    "the DLL ended the process before a result: exit code …":
      @["the DLL ended the process before a result: exit code "],
  }
  let part = page.split("## If it does not work\n")[1].split("\n## ")[0]
  var quotes: seq[string]
  for line in part.splitLines:
    if line.startsWith("- `"):
      quotes.add line[3 ..< ^1]
  doAssert quotes == expected.mapIt(it[0]), "quoted messages: " & $quotes
  for (quoted, words) in expected:
    for text in words:
      doAssert text in sources, "message missing from the sources: " & quoted
