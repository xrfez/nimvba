## Under Wine: nimvbacheck is a Windows program that loads and calls a Windows DLL.
## Builds tools/nimvbacheck.nim and checkfixture.nim (as CheckLib.dll), then runs each
## command of the tool against the hand-written files under fixtures/check/ and checks its
## JSON output and exit code.
## Saw fail first: before the tool existed it did not build. Dropping the machine check
## accepts the 32-bit header; dropping the IMAGE_FILE_DLL check accepts the tool's own .exe;
## reporting every symbol `ok` misses the stale manifest's addInts. Before `call` existed
## every call was "unexpected argument call"; dropping one of its refusals (count, range,
## kind, ragged or three-level table, error object, UTF-8) lets that call reach the stub.
import std/[assertions, compilesettings, json, os, osproc, strutils]

proc parent(path: string): string =
  ## The directory of `path` with either separator: at compile time the os module uses the
  ## target's separator, not the host's.
  path[0 ..< max(path.rfind('/'), path.rfind('\\'))]

const
  root = currentSourcePath().parent.parent.parent
  fixtures = root & "/tests/windows/fixtures/check/"
  outDir = querySetting(SingleValueSetting.outDir)
  crossBuild = "--os:windows" in querySetting(SingleValueSetting.commandLine)

proc build(src, output, flags: string): string {.compileTime.} =
  ## Builds `src` (relative to the root) as `<outDir>/<output>` and returns `output`.
  let nim = quoteShell(getCurrentCompilerExe())
  var cmd = nim & " c --hints:off --warnings:off " & flags
  if crossBuild:
    let (lines, code) = gorgeEx("cd " & quoteShell(root) & " && " & nim & " --hints:off winFlags")
    doAssert code == 0, lines
    for flag in lines.splitLines:
      if flag.len > 0:
        cmd.add " " & quoteShell(flag)
  when defined(release) or defined(danger):
    cmd.add " -d:release"
  cmd.add " --path:" & quoteShell(root & "/src") & " --path:" & quoteShell(root & "/deps/winim") &
    " --nimcache:" & quoteShell(outDir & "/" & output & "-cache") &
    " -o:" & quoteShell(outDir & "/" & output) & " " & quoteShell(root & "/" & src)
  let (log, code) = gorgeEx(cmd)
  doAssert code == 0, "build failed:\n" & cmd & "\n" & log
  output

const
  toolExe = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  checkDll = build("tests/windows/checkfixture.nim", "CheckLib.dll", "--app:lib")
  manifestText = staticRead(fixtures & "CheckLib.json")

type Outcome = object
  code: int
  json: JsonNode

proc run(args: varargs[string]): Outcome =
  ## Runs the tool; its standard output must be one JSON object.
  let cmd = quoteShellCommand(@[getAppDir() / toolExe] & @args)
  let (output, code) = execCmdEx(cmd, options = {poUsePath})
  let j =
    try:
      parseJson(output)
    except JsonParsingError:
      raiseAssert "not one JSON object from " & cmd & ":\n" & output
  doAssert j.kind == JObject, cmd & ": " & output
  Outcome(code: code, json: j)

proc messages(o: Outcome): string =
  ## Every error message, one per line.
  for e in o.json{"errors"}.getElems:
    result.add e["message"].getStr & "\n"

proc expectError(o: Outcome; code: int; parts: varargs[string]) =
  doAssert o.code == code, "exit " & $o.code & ", expected " & $code & ": " & $o.json
  doAssert not o.json["ok"].getBool, $o.json
  let text = o.messages
  for p in parts:
    doAssert p in text, "no \"" & p & "\" in:\n" & text

proc main() =
  let dir = getAppDir()
  let dll = dir / checkDll
  writeFile(dir / "CheckLib.json", manifestText)
  let work = dir / "work"
  createDir(work)

  block goodDll:
    let o = run(dll)
    doAssert o.code == 0 and o.json["ok"].getBool, $o.json
    var names: seq[string]
    for e in o.json["exports"]:
      doAssert e["status"].getStr == "ok", $e
      names.add e["name"].getStr
    doAssert names == @["greet", "addInts", "mix", "isOn", "touch", "echoCell", "describe",
      "doubleTable", "negate"], $names

  block thirtyTwoBit:
    # A DOS header pointing at a PE header for machine 0x014c (x86) with a PE32 magic.
    var header = newString(128)
    header[0] = 'M'
    header[1] = 'Z'
    header[0x3c] = char(64)
    header[64 .. 67] = "PE\0\0"
    header[68] = char(0x4c)
    header[69] = char(0x01)
    header[64 + 24] = char(0x0b)
    header[64 + 25] = char(0x01)
    let old = work / "Old32.dll"
    writeFile(old, header)
    run(old).expectError(1, old & " is a 32-bit x86 PE file (machine 0x014c); expected a " &
      "64-bit x64 DLL")
    header[68] = char(0x64)
    header[69] = char(0x86)
    let pe32 = work / "Pe32.dll"
    writeFile(pe32, header)
    run(pe32).expectError(1, pe32 & " is an x64 PE file without a PE32+ optional header")
    header[64] = 'N'
    let noPe = work / "NoPe.dll"
    writeFile(noPe, header)
    run(noPe).expectError(1, noPe & " is not a Windows DLL: it has no PE header")

  block notPe:
    let text = work / "Notes.dll"
    writeFile(text, repeat("Not a DLL, only text. ", 10))
    run(text).expectError(1, text & " is not a Windows DLL: it does not start with the MZ")

  block programNotDll:
    let exe = dir / toolExe
    run(exe).expectError(1, exe & " is a 64-bit Windows program, not a DLL")

  block missingSymbol:
    let stale = work / "Stale.json"
    writeFile(stale, manifestText.replace("addInts_ae87b3fe", "addInts_00000000"))
    let o = run(dll, "--manifest", stale)
    o.expectError(1, dll & " has no symbol addInts_00000000 for export addInts listed in " &
      stale)
    doAssert o.json["errors"][0]["export"].getStr == "addInts"
    for e in o.json["exports"]:
      let expected = if e["name"].getStr == "addInts": "missing" else: "ok"
      doAssert e["status"].getStr == expected, $e

  block unreadable:
    let none = work / "None.json"
    let o = run(dll, "--manifest=" & none)
    o.expectError(2, none & ": cannot read the manifest")
    doAssert o.json["errors"][0]["file"].getStr == none
    let broken = work / "Broken.json"
    writeFile(broken, """{"exports": [{"name": "greet", "form": "function", "params": []}]}""")
    run(dll, "--manifest", broken).expectError(2, broken &
      ": exports[0] (greet): field \"symbol\" is missing")

  block usage:
    run().expectError(2, "no DLL given; usage: nimvbacheck")
    run(dll, "--frobnicate").expectError(2, "unknown option --frobnicate")

  proc call(name: string; args = ""): Outcome =
    if args.len == 0: run(dll, "call", name) else: run(dll, "call", name, args)

  proc expectResult(o: Outcome; expected: string) =
    doAssert o.code == 0, "exit " & $o.code & ": " & $o.json
    doAssert o.json["status"].getInt == 0, $o.json
    doAssert $o.json["result"] == expected, "result " & $o.json["result"] & ", expected " &
      expected

  proc expectStatus(o: Outcome; status: int; error: string) =
    doAssert o.code == 1, "exit " & $o.code & ": " & $o.json
    doAssert o.json["status"].getInt == status, $o.json
    doAssert o.json["error"].getStr == error, $o.json

  block callScalars:
    call("greet", """["Jörg"]""").expectResult("\"héllo, Jörg\"")
    call("greet", """["Jörg 😀"]""").expectResult("\"héllo, Jörg 😀\"")
    call("addInts", "[2, 3]").expectResult("5")
    call("mix", "[-2, 200, 1.5, 9000000000, 0.25]").expectResult("9000000199.75")
    call("mix", "[1, 2, 0.5, 3]").expectResult("7.0") # e takes the manifest's default
    call("isOn", "[true]").expectResult("true")
    call("isOn", "[false]").expectResult("false")
    call("touch").expectResult("null")
    call("touch", "[]").expectResult("null")

  block callStatus:
    call("greet", """[""]""").expectStatus(2, "greet: name is empty")
    call("greet", "[null]").expectStatus(2, "greet: name is empty") # vbNullString
    call("addInts", "[2147483647, 1]").expectStatus(3, "addInts: over- or underflow")

  block callVariants:
    call("echoCell", "[[[1, 2, 3], [4, 5, 6]]]").expectResult("[[1.0,2.0,3.0],[4.0,5.0,6.0]]")
    call("describe", "[[[1, 2, 3], [4, 5, 6]]]").expectResult(
      "\"2-D (1 to 2, 1 to 3): 1.0 2.0 3.0 4.0 5.0 6.0\"")
    call("echoCell", """[[1, "a", true, null, {"error": 2015}]]""").expectResult(
      """[1.0,"a",true,null,{"error":2015}]""")
    call("describe", """[[1, "a", true, null, {"error": 2015}]]""").expectResult(
      "\"1-D (0 to 4): 1.0 a true Empty Error 2015\"")
    call("echoCell", """["Jörg 😀"]""").expectResult("\"Jörg 😀\"")
    call("echoCell", "[null]").expectResult("null")
    call("describe", "[null]").expectResult("\"Empty\"")
    call("echoCell", """[{"error": 2042}]""").expectResult("""{"error":2042}""")
    call("echoCell", "[[]]").expectResult("[]")
    call("doubleTable").expectResult("[[11.0,12.0,13.0],[21.0,22.0,23.0]]")
    let o = call("negate", "[4.5]")
    o.expectResult("null")
    doAssert $o.json["writeBack"] == """{"values":-4.5}""", $o.json
    call("negate", "[true]").expectStatus(1, "negate: values is not a number")

  block callRefused:
    call("addInts", "[1]").expectError(1, "addInts takes 2 arguments (a, b), got 1")
    call("addInts", "[1, 2, 3]").expectError(1, "addInts takes 2 arguments (a, b), got 3")
    call("mix", "[1, 2]").expectError(1, "mix takes 4 to 5 arguments (a, b, c, d, e), got 2")
    call("addInts", "[1.5, 2]").expectError(1, "addInts argument 1 (a): expected a whole " &
      "number from -2147483648 to 2147483647 (Long), got 1.5")
    call("addInts", "[1, 3000000000]").expectError(1, "addInts argument 2 (b): expected a " &
      "whole number from -2147483648 to 2147483647 (Long), got 3000000000")
    call("mix", "[1, 256, 0, 0]").expectError(1, "mix argument 2 (b): expected a whole " &
      "number from 0 to 255 (Byte), got 256")
    call("mix", "[1, 2, 1e39, 0]").expectError(1, "mix argument 3 (c): expected a number " &
      "a Single holds")
    call("greet", "[5]").expectError(1, "greet argument 1 (name): expected text (String) or " &
      "null, got 5")
    call("isOn", "[1]").expectError(1, "isOn argument 1 (flag): expected true or false " &
      "(Boolean), got 1")
    call("echoCell", "[[[1, 2], [3]]]").expectError(1, "echoCell argument 1 (value) row 2: " &
      "expected 2 values like row 1, got [3]")
    call("echoCell", "[[[1, [2]]]]").expectError(1, "echoCell argument 1 (value) row 1 " &
      "column 2: expected one value (a table has two levels), got [2]")
    call("echoCell", "[[1, [2]]]").expectError(1, "echoCell argument 1 (value) row 1: " &
      "expected an array like row 1 (a table), got 1")
    call("echoCell", """[{"error": "x"}]""").expectError(1, "echoCell argument 1 (value): " &
      "expected {\"error\": <code>} for an error value")
    # Text from the command line is UTF-16 made UTF-8; a manifest's bytes are not checked.
    let badDefault = work / "BadDefault.json"
    writeFile(badDefault, manifestText.replace(
      "\"vba\": \"String\", \"writeBack\": false, \"default\": null",
      "\"vba\": \"String\", \"writeBack\": false, \"default\": \"a\xffb\""))
    run(dll, "--manifest", badDefault, "call", "greet").expectError(1, "greet argument 1 " &
      "(name): expected valid UTF-8 text")
    call("nope", "[]").expectError(1, "has no export nope")
    call("greet", "not json").expectError(2, "the arguments are not JSON")
    call("greet", """{"name": 1}""").expectError(2, "the arguments are not a JSON array")

main()
