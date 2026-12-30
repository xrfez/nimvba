## Under Wine: README.md's first function, built by its own build line beside the first guide's
## `config.nims` and called through nimvbacheck, and its VBA checked against the module. Saw
## fail first: with README.md's `* 5 / 9` changed to `* 5 / 8`, `frontPage` failed with
## `{"status":0,"result":112.5}`.
## Then docs/guide/getting-started.md, built from its own code blocks. The Nim file, the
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
## docs/limits.md supplies the worker DLL and sliced VBA. Changing the worker multiplier
## from 2 to 3 failed the comparison with workerfixture.nim. Leaving the worker count
## out of the VBA call gave "Slices.doubleTable is called with 1 argument". Rewording the
## write-back Range message to "is updated in place" gave "limits page omits: is changed
## in place; pass a Variant variable, not a Range (v = Range(...).Value2)".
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
import formhelp, guidehelp, hostrun
from checkhelp import build, runTool

const
  limitsName = "docs/limits.md"
  limits = staticRead(root & "/" & limitsName)
  workerExample = exampleBlocks(limits, limitsName, "nim", 1)[0]
  workersError = "doubleTable: workers must be positive"
  staleError =
    "MyTool.bas does not match MyTool.dll (wordCount changed or is missing). " &
    "Import the MyTool.bas built with this DLL."
  rangeError =
    "is changed in place; pass a Variant variable, not a Range (v = Range(...).Value2)"
  bitnessError = "Slices.dll is a 64-bit library and needs 64-bit Excel for Windows."
  cellError = "doubleTable cannot be used in a cell: it is not marked vbaFormula"
  limitsErrors = [
    (20001, bitnessError),
    (20003, "a Range with more than one area"),
    (20003, cellError),
  ]
const page = staticRead(root & "/docs/guide/getting-started.md").replace("\r\n", "\n")

proc checkLimitsMessage(message: string) =
  doAssert "`" & message & "`" in limits, "limits page omits: " & message

static:
  # The square root example starts at the math import and stays in the fixture.
  let example =
    staticRead("workerfixture.nim").replace("\r\n", "\n").split("\nimport std/math")[0]
  doAssert workerExample == example,
    limitsName & ": Threads inside one call differs from workerfixture.nim"
  for message in [bitnessError, cellError, staleError, rangeError, "ok, nimvba"]:
    checkLimitsMessage(message)

proc checkMistakeBuilds(dir: string) {.compileTime.} =
  for (name, source, message) in [
    (
      "openArrayType",
      "proc summarize(values: openArray[float]) {.vbaExport.} = discard",
      "parameter 'values' has type openArray[float]",
    ),
    (
      "unsignedType", "proc summarize(count: uint32) {.vbaExport.} = discard",
      "parameter 'count' has type uint32",
    ),
    (
      "varScalar", "proc adjust(amount: var float64) {.vbaExport.} = discard",
      "var is supported on a seq[T], seq[seq[T]] or Cell parameter",
    ),
    (
      "namedDefault",
      "const Rate = 2.0\nproc adjust(amount: float64 = Rate) {.vbaExport.} = discard",
      "a default must be a literal: a number, true, false or a string",
    ),
    (
      "dangerMode", "proc adjust(amount: float64) {.vbaExport.} = discard",
      "overflowChecks is off at this proc",
    ),
    (
      "leftName", "proc LEFT(amount: float64): float64 {.vbaFormula.} = amount",
      "in a cell Excel would use its own function of that name; rename the proc",
    ),
    (
      "addressName", "proc A1(amount: float64) {.vbaExport.} = discard",
      "'A1' is a cell reference in Excel; rename the proc",
    ),
  ]:
    let file = name & ".nim"
    writeFile(dir & "/" & file, "import nimvba\n" & source & "\n")
    let flags =
      if name == "dangerMode":
        @["-d:danger"]
      else:
        @[]
    let (log, code) = runIn(
      dir,
      guideNim() & @["--compileOnly", "--app:lib", "-o:Mistake.dll"] & flags & @[file],
    )
    doAssert code != 0 and message in log, file & ": " & log
    checkLimitsMessage(message)

proc blocks(lang: string, expected: int): seq[string] {.compileTime.} =
  ## The text of each `lang` code block of the page.
  exampleBlocks(page, "getting-started.md", lang, expected)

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
  ## beside the test and writes the page's VBA there. Uses the same build setup for
  ## the limits example. Runs the starting guide's `hello.nim` and compares its last line.
  let
    sources = blocks("nim", 3)
    windows = blocks("bat", 1)[0]
    linux = blocks("sh", 1)[0]
    slices =
      windows.replace("MyTool.dll", "Slices.dll").replace("mytool.nim", "slices.nim")
    updated = windows.replace("MyTool.dll", "updated/MyTool.dll").replace(
        "mytool.nim", "updated.nim"
      )
  doAssert windows == linux, "the Windows and Linux build lines differ"
  doAssert windows.splitWhitespace[0 .. 1] == @["nim", "c"], windows
  checkVersion(["git", "--version"], "git version ")
  let
    dir = tempFolder("nimvba guide ")
    compile = guideNim()
  writeFile(dir & "/hello.nim", sources[0])
  writeFile(dir & "/mytool.nim", sources[1])
  writeFile(dir & "/slices.nim", workerExample)
  writeFile(
    dir & "/updated.nim",
    sources[1].replace(
      "wordCount*(text: string)", "wordCount*(text: string, extra = 0'i32)"
    ) & "\nproc adjust(values: var seq[float64]) {.vbaExport.} = discard\n",
  )
  checkMistakeBuilds(dir)
  writeFile(dir & "/config.nims", sources[2])
  when crossBuild:
    checkVersion(["zig", "version"], "")
    # `nim` is this compiler with the isolation options; the rest is the page's text. The
    # second build must leave the reader's own change to `zigcc` alone.
    writeFile(
      dir & "/build.sh",
      guideScript(
        linux & "test -x zigcc\necho '# mine' >> zigcc\n" & linux &
          "grep -q '# mine' zigcc\n" & slices & updated
      ),
    )
    run(dir, ["sh", "build.sh"])
  else:
    run(dir, compile & windows.splitWhitespace[2 .. ^1])
    run(dir, compile & slices.splitWhitespace[2 .. ^1])
    run(dir, compile & updated.splitWhitespace[2 .. ^1])
  let (helloOut, helloCode) = runIn(dir, compile & @["-r", "hello.nim"])
  doAssert helloCode == 0, "guide hello failed:\n" & helloOut
  let
    printed = helloOut.strip.splitLines[^1]
    expected = "Nim " & NimVersion & " builds and runs programs for " & hostCPU
  doAssert printed == expected, "hello.nim printed `" & printed & "`"
  # The compiler creates the output folder only when it links.
  copyFiles(
    dir,
    outDir,
    [
      "MyTool.dll", "MyTool.bas", "MyTool.json", "Slices.dll", "Slices.bas",
      "Slices.json",
    ],
  )
  copyFiles(
    dir & "/updated", outDir & "/updated", ["MyTool.dll", "MyTool.bas", "MyTool.json"]
  )
  removeFolder(dir)
  writeFile(outDir & "/MyTool_Usage.bas", blocks("vba", 1)[0])
  writeFile(
    outDir & "/Slices_Usage.bas", exampleBlocks(limits, limitsName, "vba", 1)[0]
  )
  "MyTool.dll"

proc buildFrontPage(): string {.compileTime.} =
  ## Builds README.md's Nim block by its build line, the last of its `sh` blocks.
  const front = staticRead(root & "/README.md").replace("\r\n", "\n")
  let
    source = exampleBlocks(front, "README.md", "nim", 1)[0]
    # The build line is indented under its step.
    fence = front.find("   ```sh\n")
    line =
      front[front.find('\n', fence) + 1 ..< front.find("   ```\n", fence + 1)].strip
    dir = tempFolder("nimvba front page ")
  doAssert line.startsWith("nim c "), "README.md: no build line: " & line
  writeFile(dir & "/temperature.nim", source)
  when crossBuild:
    writeFile(dir & "/config.nims", blocks("nim", 3)[2])
    writeFile(dir & "/build.sh", guideScript(line))
    run(dir, ["sh", "build.sh"])
  else:
    run(dir, guideNim() & line.splitWhitespace[2 .. ^1])
  copyFiles(dir, outDir, ["Temperature.dll", "Temperature.bas", "Temperature.json"])
  removeFolder(dir)
  writeFile(
    outDir & "/Temperature_Usage.bas", exampleBlocks(front, "README.md", "vba", 1)[0]
  )
  "Temperature.dll"

const
  frontDll = buildFrontPage()
  dll = buildGuide()
  slicesDll = "Slices.dll"
  manifest = staticRead(outDir & "/MyTool.json")
  tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  usage = blocks("vba", 1)[0]

let lib = openFixture(dll, manifest)
var r: VARIANT

block frontPage:
  let
    here = getAppDir()
    path = here / frontDll
    called = runTool(tool, path, "call", "toCelsius", "[212]")
  doAssert called.code == 0 and called.json == %*{"status": 0, "result": 100.0},
    called.text
  let manifest = parseFile(path.changeFileExt("json"))
  doAssert manifest["exports"][0]["cell"].getBool, "toCelsius is not for cells"
  checkGuideUsage(tool, path, here / "Temperature_Usage.bas")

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
  checkGuideUsage(tool, here / dll, here / "MyTool_Usage.bas")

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
  doAssert staleError in page, "the page does not say: " & staleError
  for words in [
    "Err.Raise 20002, \"MyTool\", StaleText(", "MyTool.bas does not match MyTool.dll",
    " changed or ", "nvl_verb = \"is\"",
    "\" missing). Import the MyTool.bas built with this DLL.\"",
  ]:
    doAssert words in module, "the module does not say: " & words

block updatedModule:
  let
    here = getAppDir()
    updated = here / "updated" / dll
    stale = runTool(tool, updated, "--bas", here / dll.changeFileExt("bas"))
    module = readFile(updated.changeFileExt("bas"))
  doAssert stale.code == 1 and "(export wordCount)" in stale.text and
    "the module is stale" in stale.text, stale.text
  doAssert "If IsObject(values) Then NeedsVariable \"adjust\", \"values\"" in module
  doAssert "Err.Raise 20003, \"MyTool\", name & \": \" & param & _" in module
  doAssert rangeError in module

block slicedCalls:
  let
    here = getAppDir()
    path = here / slicesDll
    checked = runTool(
      tool,
      path,
      "--bas",
      path.changeFileExt("bas"),
      "--usage",
      here / "Slices_Usage.bas",
    )
  doAssert checked.code == 0 and checked.json["usage"]["calls"].getInt == 1,
    checked.text
  let
    doubled = runTool(tool, path, "call", "doubleTable", "[[[1, 2], [3, 4]], 1]")
    invalid = runTool(tool, path, "call", "doubleTable", "[[[1, 2]], 0]")
  doAssert doubled.code == 0 and
    doubled.json == %*{"status": 0, "result": [[2.0, 4.0], [6.0, 8.0]]}, doubled.text
  doAssert invalid.code == 1 and invalid.json == %*{"status": 2, "error": workersError},
    invalid.text
  for (arg, kind) in [("null", "Empty"), ("\"text\"", "text")]:
    let
      badCell = runTool(tool, path, "call", "doubleTable", "[[[" & arg & "]], 1]")
      message = "row 1, column 1 holds " & kind & ", expected a number"
    doAssert badCell.code == 1 and
      badCell.json == %*{"status": 1, "error": "doubleTable: rows: " & message},
      badCell.text
    checkLimitsMessage(message)

block limitsMessages:
  let module =
    readFile(getAppDir() / slicesDll.changeFileExt("bas")).replace("\r\n", "\n")
  for (number, message) in limitsErrors:
    let messageAt = module.find(message)
    doAssert messageAt >= 0, "the module omits: " & message
    let raised = module.rfind("Err.Raise " & $number & ",", last = messageAt)
    doAssert raised >= 0 and message in module[raised ..< module.find("End ", raised)],
      "the module does not raise " & $number & " with: " & message
  doAssert "RangeValues(rows, \"doubleTable\", \"rows\")" in module
  doAssert "If nvl_c <> 0 Then Fail \"doubleTable\", nvl_r" in module
  doAssert "Err.Raise 20003, \"Slices\", nvl_text" in module
  doAssert "Public Function Slices_SelfCheck() As Variant\n" &
    "    Err.Raise 20001, \"Slices\", \"" & bitnessError & "\"" in module
  const builtins = staticRead(root & "/src/nimvba/builtins.nim")
  doAssert "ok, nimvba " in builtins
