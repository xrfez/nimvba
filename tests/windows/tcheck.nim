## Under Wine: nimvbacheck is a Windows program that loads and calls a Windows DLL.
## Builds tools/nimvbacheck.nim and checkfixture.nim (as CheckLib.dll), then runs each
## command of the tool against the hand-written files under fixtures/check/ and checks its
## JSON output and exit code.
## Saw fail first: before the tool existed it did not build. Dropping the machine check
## accepts the 32-bit header; dropping the IMAGE_FILE_DLL check accepts the tool's own .exe;
## reporting every symbol `ok` misses the stale manifest's addInts.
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
    doAssert names == @["greet", "addInts", "mix", "isOn", "touch"], $names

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

main()
