## Under Wine: docs/guide/check-dll.md, its files and command lines read out of the page and
## checked on the first guide's `mytool.nim` and `config.nims`. The builds and text checks run
## at compile time, including `wine --version` when Wine is installed. Each `sh` call must
## be the `bat` line after `wine `. The test runs the `bat` calls with `cmd /c` at runtime and
## compares their answers and exit codes. Quoted messages are checked against the sources.
## Saw fail first: with Wine off PATH and an unconditional version check, `--compile-only`
## failed with "wine --version printed ``, the page says `wine-10.0`".
## Saw fail first, one change each to the page:
## - `"result":4}` made `"result":5}`: "answer 2 differs".
## - `wine-10.0` made `Wine 10.0`: "wine --version printed `wine-8.0 ...".
## - `wine ./nimvbacheck.exe` in the `sh` call line: "no sh block".
## - "did not load" made "did not open" in a quoted message: "quoted messages: ...".
import std/[assertions, json, os, osproc, sequtils, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/check-dll.md"
  page = staticRead(root & "/" & pageName).replace("\r\n", "\n")
  startName = "docs/guide/getting-started.md"
  start = staticRead(root & "/" & startName).replace("\r\n", "\n")
  bat = exampleBlocks(page, pageName, "bat", 4)
  jsons = exampleBlocks(page, pageName, "json", 5)
  sources =
    staticRead(root & "/tools/nimvbacheck.nim") &
    staticRead(root & "/tools/nimvbacheck/variantjson.nim") &
    staticRead(root & "/tools/nimvbacheck/pe.nim") &
    staticRead(root & "/src/nimvba/codegen.nim")

proc buildPage() {.compileTime.} =
  let
    nimBlocks = exampleBlocks(page, pageName, "nim", 2)
    sh = exampleBlocks(page, pageName, "sh", 6)
    texts = exampleBlocks(page, pageName, "text", 2)
    vba = exampleBlocks(page, pageName, "vba", 2)
    first = exampleBlocks(start, startName, "nim", 3)
    dir = tempFolder("nimvba guide check ")

  # The two ways to build the tool, then the program the page says they write.
  when crossBuild:
    doAssert sh[2] == "wine --version\n" and sh[3] == "nim winCheck\n", $sh
    for command in [0, 2, 3]:
      let printed = "wine " & bat[command]
      doAssert printed in sh, "no sh block `" & printed.strip & "`"
    if gorgeEx("command -v wine").exitCode == 0:
      let (version, ran) =
        runIn(dir, ["sh", "-c", sh[2].strip & " 2>/dev/null"], ["WINEDEBUG=-all"])
      # The page's line, the version in it aside.
      let
        shown = page.split("It prints a line like `")[1].split('`')[0]
        prefix = shown.strip(leading = false, chars = Digits + {'.'})
        printed = version.strip
      doAssert ran == 0 and printed.startsWith(prefix) and
        printed.substr(prefix.len, prefix.len)[0] in Digits,
        "wine --version printed `" & printed & "`, the page says `" & shown & "`"
    else:
      echo "tguidecheck: Wine was absent at compile time, skipping wine --version."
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

  writeFile(dir & "/trymytool.nim", nimBlocks[0])
  writeFile(dir & "/args.json", jsons[0])
  writeFile(dir & "/Mine.bas", vba[0])
  writeFile(dir & "/Bad.bas", vba[1])
  writeFile(dir & "/mytool.nim", first[1])
  let (said, tried) = runIn(dir, guideNim() & @["-r", "trymytool.nim"])
  doAssert sh[0] == "nim c -r trymytool.nim\n" and tried == 0 and
    said.strip.splitLines[^1] == texts[0].strip, "trymytool.nim printed:\n" & said

  buildDll(first[1])
  let files =
    ["nimvbacheck.exe", "MyTool.dll", "MyTool.bas", "MyTool.json", "args.json"]
  copyFiles(dir, outDir & "/original", @files & @["Mine.bas", "Bad.bas"])
  buildDll(nimBlocks[1])
  copyFiles(dir, outDir & "/changed", files)
  removeFolder(dir)

static:
  buildPage()

static:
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

proc answers(dir: string, number, command, expected: int) =
  let (output, code) = execCmdEx(
    "cmd /c " & bat[command].strip & " 2>stderr.txt",
    options = {poUsePath},
    workingDir = dir,
  )
  # On Windows `echo` ends its line in CRLF.
  let got = output.replace("\\r\\n", "\\n").strip
  doAssert code == expected and parseJson(got) == parseJson(jsons[number]),
    "answer " & $(number + 1) & " differs, exit " & $code & ":\n" & got

let original = getAppDir() / "original"
answers(original, 1, 0, 0)
answers(original, 3, 2, 0)
answers(original, 4, 3, 1)
answers(getAppDir() / "changed", 2, 0, 1)
