## Under Wine: the Word kit contains a Windows x64 DLL and nimvbacheck loads it.
## Saw fail first: the kit task was absent, a wrong host broke --bas, and a changed
## number result broke the expected DLL calls.
import std/[assertions, compilesettings, hashes, json, os, strutils]
import checkhelp

const
  tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  kitOut = outDir & "/kit"
  nim = quoteShell(getCurrentCompilerExe())

static:
  let env =
    if "--os:windows" notin querySetting(SingleValueSetting.commandLine):
      "set \"NIMVBA_KIT_OUT=" & kitOut & "\" && "
    else:
      "NIMVBA_KIT_OUT=" & quoteShell(kitOut) & " "
  let cmd = "cd " & quoteShell(root) & " && " & env & nim & " --skipParentCfg:on --hints:off hostcheckKit "
  let (invalid, invalidCode) = gorgeEx(cmd & "excel")
  doAssert invalidCode != 0 and "usage: nim hostcheckKit word" in invalid,
    "kit builder accepted a different host: " & invalid
  let (log, code) = gorgeEx(cmd & "word")
  doAssert code == 0, "Word kit build failed: " & log

const
  manifest = staticRead(root & "/.nimcache/hostcheck/" & $hash(kitOut) & "/HostCheck.json")
  runner = staticRead(root & "/examples/hostcheck/runner.bas")

let
  dir = getAppDir() / "kit" / "word"
  dll = dir / "HostCheck.dll"
  bas = dir / "HostCheck.bas"
  manifestPath = getAppDir() / "HostCheck.json"
  usage = getAppDir() / "Runner.bas"

var files: seq[string]
for path in walkFiles(dir / "*"):
  files.add path.extractFilename
doAssert files.len == 3 and "HostCheck.dll" in files and "HostCheck.bas" in files and
  "README.txt" in files, $files

writeFile(manifestPath, manifest)
writeFile(usage, runner.replace("\r\n", "\n").replace("\n", "\r\n"))
doAssert readFile(bas).endsWith(readFile(usage)), "the VBA runner is missing from HostCheck.bas"
doAssert parseJson(manifest)["host"].getStr == "word"
runTool(tool, dll, "--manifest", manifestPath, "--bas", bas, "--usage", usage).expectResultOk

proc check(name, args, expected: string; code = 0) =
  let path = getAppDir() / "args.json"
  writeFile(path, args)
  let got = runTool(tool, dll, "--manifest", manifestPath, "call", name, "@" & path)
  doAssert got.code == code and got.json == parseJson(expected), name & ": " & got.text

check("hcNumber", "[3,4]", """{"status":0,"result":7}""")
check("hcText", "[]", """{"status":0,"result":"hello, Jörg"}""")
check("hcList", "[[1,2]]", """{"status":0,"result":[2.0,4.0]}""")
check("hcTable", "[]", """{"status":0,"result":[[1.0,2.0],[3.0,4.0]]}""")
check("hcCell", "[false]", """{"status":0,"result":true}""")
check("hcWriteBack", "[4]", """{"status":0,"result":9,"writeBack":{"value":9.0}}""")
check("hcSub", "[]", """{"status":0,"result":null}""")
check("hcDefault", "[5]", """{"status":0,"result":10}""")
check("hcError", "[]", """{"status":2,"error":"hcError: HostCheck raised on purpose"}""", 1)
