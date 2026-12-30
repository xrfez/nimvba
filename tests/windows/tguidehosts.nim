## Under Wine: docs/guide/hosts.md, its Nim file and build line read out of the page and run
## once for each program's define value, on Linux beside the `config.nims` of
## docs/guide/getting-started.md, which the page sends a Linux reader to. Each DLL is called
## through nimvbacheck and each of the page's VBA blocks is checked against its module.
## Saw fail first: changing `splitWhitespace` to `splitLines` in the page returned 1, not 3.
## Saw fail first: with 4 words expected, "word guide example expected 4 words".
import std/[assertions, json, os, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/hosts.md"
  page = staticRead(root & "/" & pageName)
  source = exampleBlocks(page, pageName, "nim", 1)[0]
  line = exampleBlocks(page, pageName, "sh", 1)[0]
  startName = "docs/guide/getting-started.md"
  config = exampleBlocks(staticRead(root & "/" & startName), startName, "nim", 3)[2]
  hosts = ["word", "access", "powerpoint", "outlook", "other"]
  usages = exampleBlocks(page, pageName, "vba", hosts.len)
  files = ["TextTools.dll", "TextTools.bas", "TextTools.json"]
  builtins = staticRead(root & "/src/nimvba/builtins.nim")
  hostSource = staticRead(root & "/src/nimvba/hosts.nim")

proc buildExamples() {.compileTime.} =
  let dir = tempFolder("nimvba guide hosts ")
  defer:
    removeFolder(dir)
  writeFile(dir & "/texttools.nim", source)
  writeFile(dir & "/config.nims", config)
  doAssert line.splitWhitespace[0 .. 1] == @["nim", "c"], line
  for i, host in hosts:
    let script = line.replace("-d:nimvbaHost=word", "-d:nimvbaHost=" & host)
    let command =
      when crossBuild:
        writeFile(dir & "/build.sh", guideScript(script))
        @["sh", "build.sh"]
      else:
        guideNim() & script.splitWhitespace[2 .. ^1]
    let (log, code) = runIn(dir, command)
    doAssert code == 0, host & " guide build failed:\n" & log
    let dest = outDir & "/" & host
    copyFiles(dir, dest, files)
    writeFile(dest & "/Example.bas", usages[i])

static:
  buildExamples()

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")

for host in hosts:
  let
    dir = getAppDir() / host
    dll = dir / files[0]
    manifest = dir / files[2]
  doAssert parseFile(manifest)["host"].getStr == host, "Wrong host module for " & host
  checkGuideUsage(tool, dll, dir / "Example.bas")
  let args = dir / "args.json"
  writeFile(args, """["one two three"]""")
  let outcome = runTool(tool, dll, "call", "countWords", "@" & args)
  doAssert outcome.code == 0 and outcome.json["result"] == %3,
    host & " guide example expected 3 words: " & outcome.text

block troubleshootingMessages:
  var messages = builtins & hostSource
  for host in hosts:
    messages.add readFile(getAppDir() / host / files[1])
  let troubleshooting = page.split("## If it does not work", 1)[1]
  for line in troubleshooting.splitLines:
    if line.startsWith("- `"):
      let message = line.split('`', 2)[1]
      doAssert message in messages, "Guide message missing from nimvba: " & message
