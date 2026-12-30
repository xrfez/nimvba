## Under Wine: the README's Quick Start, built from its own code blocks. The Nim file and the
## build commands are read out of README.md and run in a fresh folder that holds no file of
## this repository, with the library reached only through `--path:` (to `src` and the locked
## winim), as an installed package is. Parent, user and Nimble paths are switched off. The
## two functions are then called in the DLL, and the README's VBA is checked against the
## generated module. On Linux the cross-build commands run; the Windows command is compared
## with them, being the same without the cross options.
## The example in Threads inside one call must match the DLL fixture. Changing its
## multiplier from 2 to 3 broke the comparison.
## Saw fail first: with the Quick Start that built the example from a clone, the file did not
## compile: "README.md: Quick Start has 1 sh blocks, expected 2".
## The folder, the copies and the program starts go through `hostrun.nim`, which needs no shell
## line. Saw fail first: with the folder not passed to the started program, "README build
## failed" (`sh: cannot open build.sh`); with the copy left out, `cannot open file` for the
## manifest.
import std/[assertions, compilesettings, json, os, strutils]
import winim/inc/[objbase, windef]
import formhelp, hostrun
from checkhelp import build, runTool

const readme = staticRead(root & "/README.md").replace("\r\n", "\n")

static:
  # The square root example starts at the math import and stays in the fixture.
  let example =
    staticRead("workerfixture.nim").replace("\r\n", "\n").split("\nimport std/math")[0]
  doAssert "\n```nim\n" & example & "```\n" in readme,
    "README.md: Threads inside one call differs from workerfixture.nim"

proc blocks(lang: string, expected: int): seq[string] {.compileTime.} =
  ## The text of each `lang` code block in the README's "Quick Start" section.
  let start = readme.find("\n## Quick Start\n")
  doAssert start >= 0, "README.md has no Quick Start section"
  let section = readme[start + 1 .. ^1].split("\n## ")[0]
  var inside = false
  var text = ""
  for line in section.splitLines:
    if inside and line == "```":
      result.add text
      inside = false
    elif inside:
      text.add line & "\n"
    elif line == "```" & lang:
      inside = true
      text = ""
  doAssert result.len == expected,
    "README.md: Quick Start has " & $result.len & " " & lang & " blocks, expected " &
      $expected

proc words(command: string): seq[string] {.compileTime.} =
  command.replace("\\\n", " ").splitWhitespace

proc isCrossOption(word: string): bool {.compileTime.} =
  for prefix in [
    "--os:", "--cpu:", "--cc:", "--clang.", "--passC:", "--passL:", "x86_64-"
  ]:
    if word.startsWith(prefix):
      return true
  result = false

proc run(dir: string, command: openArray[string]) {.compileTime.} =
  let (output, code) = runIn(dir, command)
  doAssert code == 0,
    "README build failed in " & dir & ":\n" & command.join(" ") & "\n" & output

proc buildQuickStart(): string {.compileTime.} =
  ## Builds the README's file by the README's commands; copies the DLL, the module and the
  ## manifest beside the test and writes the README's VBA there.
  let
    source = blocks("nim", 1)[0]
    windows = blocks("bat", 1)[0]
    shell = blocks("sh", 2)
    nim = getCurrentCompilerExe()
    isolation = [
      "--hints:off",
      "--warnings:off",
      "--skipParentCfg",
      "--skipUserCfg",
      "--clearNimblePath",
      "--path:" & root & "/src",
      "--path:" & root & "/deps/winim",
    ]
  var options = ""
  for option in isolation:
    options.add " " & quoteShell(option)
  doAssert windows.words[0 .. 1] == @["nim", "c"], windows
  var crossLess: seq[string]
  for word in shell[1].words:
    if not word.isCrossOption:
      crossLess.add word
  doAssert windows.words == crossLess,
    "the Windows command is not the Linux one without the cross options:\n" & $crossLess
  let dir = tempFolder("nimvba-readme-")
  writeFile(dir & "/mytool.nim", source)
  when crossBuild:
    # `nim` is this compiler with the isolation options; the rest is the README's text.
    writeFile(
      dir & "/build.sh",
      "set -eu\nunset TEMP TMP\n" & "nim() { [ \"$1\" = c ]; shift; " & quoteShell(nim) &
        " c" & options & " --nimcache:cache \"$@\"; }\n" & shell[0] & shell[1],
    )
    run(dir, ["sh", "build.sh"])
  else:
    run(dir, @[nim, "c"] & @isolation & "--nimcache:cache" & windows.words[2 .. ^1])
  # The compiler creates the output folder only when it links.
  copyFiles(dir, outDir, ["MyTool.dll", "MyTool.bas", "MyTool.json"])
  removeFolder(dir)
  writeFile(outDir & "/MyTool_Usage.bas", blocks("vba", 1)[0])
  "MyTool.dll"

const
  dll = buildQuickStart()
  manifest = staticRead(outDir & "/MyTool.json")
  tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  usage = blocks("vba", 1)[0]

let lib = openFixture(dll, manifest)
var r: VARIANT

block formula:
  doAssert "hypotenuse(3, 4)" in usage and lib.entry("hypotenuse")["cell"].getBool
  let hypotenuse =
    load[proc(a, b: float64, r: Out): Status {.stdcall.}](lib, "hypotenuse")
  doAssert hypotenuse(3.0, 4.0, addr r) == 0
  doAssert r.vt == VT_R8 and r.dblVal == 5.0
  clear(r)

block vbaOnly:
  doAssert "wordCount(\"from nim to excel\")" in usage
  doAssert not lib.entry("wordCount")["cell"].getBool
  let wordCount =
    load[proc(a: ptr uint16, r: Out): Status {.stdcall.}](lib, "wordCount")
  let text = bstrOf("from nim to excel")
  doAssert wordCount(cast[ptr uint16](text), addr r) == 0
  doAssert r.vt == VT_I4 and r.lVal == 4
  clear(r)
  SysFreeString(text)

block vbaMatchesModule:
  let here = getAppDir()
  let outcome = runTool(
    tool, here / dll, "--bas", here / "MyTool.bas", "--usage", here / "MyTool_Usage.bas"
  )
  doAssert outcome.code == 0, outcome.text
