## Under Wine: docs/guide/release.md, its `config.nims` and its two build lines read out of the
## page and run on the first guide's `mytool.nim`. The DLL of `nim c mytool.nim` alone is
## called through nimvbacheck, the page's messages are looked up in the generated module, and
## with Zig the DLL's import table is compared with the DLLs it may name.
## Saw fail first, one change each:
## - `switch("out", ...)` removed from the page's `config.nims`: the copy of MyTool.dll failed.
## - `release = true` in the page's `config.nims`: "hello.nim" was built as a DLL and did not run.
## - `wordCount` expected 3 instead of 4: "wordCount: expected 3".
## - "not found beside" reworded in the page: "Guide message missing from the module".
## - The disabled-macros message treated as nimvba's: "expected 9 quoted messages".
## - `kernel32.dll` removed from the allowed imports: "new dependency: kernel32.dll".
import std/[assertions, json, os, sequtils, strutils]
import checkhelp, guidehelp, hostrun
from formhelp import crossBuild

const
  pageName = "docs/guide/release.md"
  page = staticRead(root & "/" & pageName)
  config = exampleBlocks(page, pageName, "nim", 1)[0]
  lines = exampleBlocks(page, pageName, "sh", 2)
  startName = "docs/guide/getting-started.md"
  start = exampleBlocks(staticRead(root & "/" & startName), startName, "nim", 3)
  hello = start[0]
  source = start[1]
  files = ["MyTool.dll", "MyTool.bas", "MyTool.json"]
  builtins = staticRead(root & "/src/nimvba/builtins.nim")

proc buildExample() {.compileTime.} =
  ## Runs each build line of the page in a new folder, beside the page's `config.nims`, and
  ## keeps each line's files. The `hello.nim` of the first guide must still build as a program.
  for i, line in lines:
    let dir = tempFolder("nimvba guide release " & $i & " ")
    writeFile(dir & "/mytool.nim", source)
    writeFile(dir & "/config.nims", config)
    writeFile(dir & "/hello.nim", hello)
    doAssert line.splitWhitespace[0 .. 1] == @["nim", "c"], line
    let command =
      when crossBuild:
        writeFile(dir & "/build.sh", guideScript(line))
        @["sh", "build.sh"]
      else:
        guideNim() & line.splitWhitespace[2 .. ^1]
    let (log, code) = runIn(dir, command)
    doAssert code == 0, "release guide build failed:\n" & line & "\n" & log
    copyFiles(dir, outDir & "/line" & $i, files)
    let (said, ran) = runIn(dir, guideNim() & @["-r", "hello.nim"])
    doAssert ran == 0 and "builds and runs programs" in said, "hello.nim:\n" & said
    removeFolder(dir)

static:
  buildExample()

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
let dll = getAppDir() / "line1" / files[0]

proc imports(path: string): seq[string] =
  ## The DLL names in the import table of the 64-bit PE file at `path`.
  let bytes = readFile(path)
  proc number(at, size: int): int =
    for i in countdown(size - 1, 0):
      result = result shl 8 or ord(bytes[at + i])

  let
    pe = number(0x3C, 4)
    optional = pe + 24
    sections = optional + number(pe + 20, 2)
    count = number(pe + 6, 2)
  proc offset(rva: int): int =
    for i in 0 ..< count:
      let header = sections + 40 * i
      let start = number(header + 12, 4)
      if rva >= start and rva < start + number(header + 16, 4):
        return rva - start + number(header + 20, 4)
    raiseAssert "no section holds address " & $rva

  # The import directory is the second entry after the 112 fixed bytes of a PE32+ header.
  var descriptor = offset(number(optional + 120, 4))
  while number(descriptor + 12, 4) != 0:
    let name = offset(number(descriptor + 12, 4))
    result.add bytes[name ..< bytes.find('\0', name)]
    descriptor += 20

block calls:
  let args = getAppDir() / "args.json"
  for (name, value, expected) in [
    ("hypotenuse", "[3, 4]", %5.0), ("wordCount", """["from nim to excel"]""", %4)
  ]:
    writeFile(args, value)
    let outcome = runTool(tool, dll, "call", name, "@" & args)
    doAssert outcome.code == 0 and outcome.json["result"] == expected,
      name & ": expected " & $expected & ": " & outcome.text

block guideMessages:
  # A quoted message is one code span that is a whole line, or a whole list item; `…` stands
  # for what is filled in. The module's long texts are literals continued on the next line.
  var module = ""
  for row in readFile(dll.changeFileExt("bas")).splitLines:
    if module.endsWith("\" & _") and row.strip.startsWith("\""):
      module.setLen(module.len - 5)
      module.add row.strip.substr(1)
    else:
      module.add "\n" & row
  module.add builtins
  var messages: seq[string]
  for line in page.splitLines:
    var text = line
    text.removePrefix("- ")
    if text.len > 1 and text[0] == '`' and text.find('`', 1) == text.high:
      messages.add text[1 ..< ^1]
  # Office supplies these messages.
  messages.keepItIf(
    not it.startsWith("Microsoft has blocked") and
      it != "The macros in this project are disabled."
  )
  doAssert messages.len == 9, "expected 9 quoted messages: " & $messages
  for message in messages & "ok, nimvba":
    for part in message.split("…"):
      doAssert part in module, "Guide message missing from the module: " & part

when crossBuild:
  # A new dependency of the DLL is one the colleague's computer may not have.
  block importTable:
    let names = imports(dll).mapIt(it.toLowerAscii)
    doAssert "kernel32.dll" in names, "import table not read: " & $names
    for name in names:
      doAssert name == "kernel32.dll" or name.startsWith("api-ms-win-crt-"),
        "new dependency: " & name
    echo "imports: ", names.join(" ")
