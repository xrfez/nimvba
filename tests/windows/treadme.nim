## Under Wine: docs/guide/getting-started.md, built from its own code blocks. The Nim file, the
## `config.nims` and the build line are read out of the page and run in a fresh folder, with a
## space in its name, that holds no file of this repository, with the library reached only
## through `--path:` (to `src` and the locked winim), as an installed package is. Parent, user
## and Nimble paths are switched off. The two functions are called directly and through
## nimvbacheck. The page's VBA and failure messages are checked against the module. On Linux the
## page's Linux line runs; on Windows its Windows line, which is the same, beside the same
## `config.nims`. The page's `hello.nim` is run with `nim c -r` and its last line is compared.
## Saw fail first, each by changing the page: without the `clang.options.linker` switch,
## "unable to find dynamic system library"; without `defined(dll)`, the native run built a
## Windows program; without `fileExists`, the edited `zigcc` was written over; with `zigcc`
## unquoted for `chmod`, the script was not found in the folder with a space.
## The example in Threads inside one call must match the DLL fixture. Changing its
## multiplier from 2 to 3 broke the comparison.
## The folder, the copies and the program starts go through `hostrun.nim`, which needs no shell
## line. Saw fail first: with the folder not passed to the started program, "guide build
## failed" (`sh: cannot open build.sh`); with the copy left out, `cannot open file` for the
## manifest.
## Saw fail first: changing only the Linux build line to `-d:danger` gave "the Windows and
## Linux build lines differ". Changing only the checker's arguments gave 4.0 from hypotenuse
## and 3 from wordCount. Omitting "changed or" from the page failed the error text check.
## With the hello block left out, "getting-started.md has 2 nim blocks, expected 3".
## Changing its echo to `echo "no"` gave "hello.nim printed `no`". Omitting the error 193
## words from the page gave "the page does not say: is not a 64-bit Windows library
## (Windows error 193).".
## Saw fail first: changing Git's version prefix to `Git` and Zig's output to `0.x.1`
## failed the version-line check. Changing `is missing` to `is absent` in the guide failed
## the whole-message check. Changing the module's `nvl_verb = "is"` to `nvl_verb = "are"`
## or its ` missing).` to ` absent).` failed the corresponding text check. Replacing the
## checker's expected hypotenuse result with null failed with `{"status":0,"result":5.0}`.
import std/[assertions, compilesettings, json, os, sequtils, strutils]
import winim/inc/[objbase, windef]
import formhelp, hostrun
from checkhelp import build, runTool

const readme = staticRead(root & "/README.md").replace("\r\n", "\n")
const page = staticRead(root & "/docs/guide/getting-started.md").replace("\r\n", "\n")

static:
  # The square root example starts at the math import and stays in the fixture.
  let example =
    staticRead("workerfixture.nim").replace("\r\n", "\n").split("\nimport std/math")[0]
  doAssert "\n```nim\n" & example & "```\n" in readme,
    "README.md: Threads inside one call differs from workerfixture.nim"

proc blocks(lang: string, expected: int): seq[string] {.compileTime.} =
  ## The text of each `lang` code block of the page.
  var inside = false
  var text = ""
  for line in page.splitLines:
    if inside and line == "```":
      result.add text
      inside = false
    elif inside:
      text.add line & "\n"
    elif line == "```" & lang:
      inside = true
      text = ""
  doAssert result.len == expected,
    "getting-started.md has " & $result.len & " " & lang & " blocks, expected " &
      $expected

proc run(dir: string, command: openArray[string]) {.compileTime.} =
  let (output, code) = runIn(dir, command)
  doAssert code == 0,
    "guide build failed in " & dir & ":\n" & command.join(" ") & "\n" & output

proc checkVersion(command: openArray[string], prefix: string) {.compileTime.} =
  let
    (output, code) = runIn(root, command)
    line = output.strip
    version = line.substr(prefix.len)
    parts = version.split({'+', '-'}, maxsplit = 1)[0].split('.', maxsplit = 3)
  # Git for Windows and Zig development builds append suffixes to the three numbers.
  doAssert code == 0 and line.startsWith(prefix) and
    version.allCharsInSet(Digits + Letters + {'.', '-', '+'}) and parts.len >= 3 and
    parts[0 .. 2].allIt(it.len > 0 and it.allCharsInSet(Digits)),
    command.join(" ") & " did not print a version line: " & line

proc buildGuide(): string {.compileTime.} =
  ## Builds the page's file by the page's line; copies the DLL, the module and the manifest
  ## beside the test and writes the page's VBA there. Runs the page's `hello.nim` and compares
  ## its last line.
  let
    sources = blocks("nim", 3)
    windows = blocks("bat", 1)[0]
    linux = blocks("sh", 1)[0]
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
  doAssert windows == linux, "the Windows and Linux build lines differ"
  doAssert windows.splitWhitespace[0 .. 1] == @["nim", "c"], windows
  checkVersion(["git", "--version"], "git version ")
  let
    dir = tempFolder("nimvba guide ")
    compile = @[nim, "c"] & @isolation & "--nimcache:cache"
  writeFile(dir & "/hello.nim", sources[0])
  writeFile(dir & "/mytool.nim", sources[1])
  writeFile(dir & "/config.nims", sources[2])
  when crossBuild:
    checkVersion(["zig", "version"], "")
    # `nim` is this compiler with the isolation options; the rest is the page's text. The
    # second build must leave the reader's own change to `zigcc` alone.
    writeFile(
      dir & "/build.sh",
      "set -eu\nunset TEMP TMP\n" & "nim() { [ \"$1\" = c ]; shift; " & quoteShell(nim) &
        " c" & options & " --nimcache:cache \"$@\"; }\n" & linux &
        "test -x zigcc\necho '# mine' >> zigcc\n" & linux & "grep -q '# mine' zigcc\n",
    )
    run(dir, ["sh", "build.sh"])
  else:
    run(dir, compile & windows.splitWhitespace[2 .. ^1])
  let (helloOut, helloCode) = runIn(dir, compile & @["-r", "hello.nim"])
  doAssert helloCode == 0, "guide hello failed:\n" & helloOut
  let
    printed = helloOut.strip.splitLines[^1]
    expected = "Nim " & NimVersion & " builds and runs programs for " & hostCPU
  doAssert printed == expected, "hello.nim printed `" & printed & "`"
  # The compiler creates the output folder only when it links.
  copyFiles(dir, outDir, ["MyTool.dll", "MyTool.bas", "MyTool.json"])
  removeFolder(dir)
  writeFile(outDir & "/MyTool_Usage.bas", blocks("vba", 1)[0])
  "MyTool.dll"

const
  dll = buildGuide()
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

block checkerCalls:
  let path = getAppDir() / dll
  for (name, args, expected) in [
    ("hypotenuse", "[3, 4]", %5.0), ("wordCount", """["from nim to excel"]""", %4)
  ]:
    let outcome = runTool(tool, path, "call", name, args)
    doAssert outcome.code == 0 and outcome.json == %*{"status": 0, "result": expected},
      name & ": " & outcome.text

block failureMessages:
  let module = readFile(getAppDir() / "MyTool.bas")
  for words in [
    "MyTool.dll was not found beside this workbook", "Copy it into that folder.",
    "MyTool.dll is a 64-bit library and needs 64-bit Excel for Windows.",
    "is not a 64-bit Windows library (Windows error 193).",
  ]:
    doAssert words in page, "the page does not say: " & words
    doAssert words in module, "the module does not say: " & words
  const stale =
    "MyTool.bas does not match MyTool.dll (wordCount changed or is missing). " &
    "Import the MyTool.bas built with this DLL."
  doAssert stale in page, "the page does not say: " & stale
  for words in [
    "MyTool.bas does not match MyTool.dll", " changed or ", "nvl_verb = \"is\"",
    "\" missing). Import the MyTool.bas built with this DLL.\"",
  ]:
    doAssert words in module, "the module does not say: " & words
