## Under Wine: each kit contains a Windows x64 DLL and nimvbacheck loads it.
## `nim hostcheckKit` is started with its arguments, folder and NIMVBA_KIT_OUT, through
## `hostrun.nim`, not a shell line (`cd`, `set` or `&&`).
## Saw fail first: the kit task was absent, a wrong host broke --bas, and a changed
## number result broke the expected DLL calls. The Word-only task refused Access.
## A shell line was not a program ("Requested command not found").
import std/[assertions, hashes, json, os, strutils]
import checkhelp, hostrun

const
  kitHosts = ["word", "access", "powerpoint", "outlook"]
  readmeMarkers = [".docm", ".accdb", ".pptm", "VbaProject.otm"]
  kitOut = outDir & "/kit"
  cache = root & "/.nimcache/hostcheck/" & $hash(kitOut)

proc hostcheckKit(host: string): tuple[output: string, exitCode: int] {.compileTime.} =
  ## `nim hostcheckKit host` in the project folder, with NIMVBA_KIT_OUT set to the kit folder.
  runIn(
    root,
    [getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", "hostcheckKit", host],
    ["NIMVBA_KIT_OUT=" & kitOut],
  )

const tool = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")

static:
  for host in kitHosts:
    let (log, code) = hostcheckKit(host)
    doAssert code == 0, host & " kit build failed: " & log

const
  manifests = block:
    var data: array[kitHosts.len, string]
    for i, host in kitHosts:
      data[i] = staticRead(cache & "/" & host & "/HostCheck.json")
    data
  runner = staticRead(root & "/examples/hostcheck/runner.bas")

proc check(dll, manifest, name, args, expected: string, code = 0) =
  let path = getAppDir() / "args.json"
  writeFile(path, args)
  let got = runTool(tool, dll, "--manifest", manifest, "call", name, "@" & path)
  doAssert got.code == code and got.json == parseJson(expected),
    dll & " " & name & ": " & got.text

for i, host in kitHosts:
  let
    dir = getAppDir() / "kit" / host
    dll = dir / "HostCheck.dll"
    bas = dir / "HostCheck.bas"
    manifestPath = getAppDir() / "HostCheck.json"
    usage = getAppDir() / "Runner.bas"

  var files: seq[string]
  for path in walkFiles(dir / "*"):
    files.add path.extractFilename
  doAssert files.len == 3 and "HostCheck.dll" in files and "HostCheck.bas" in files and
    "README.txt" in files, host & ": " & $files
  doAssert readmeMarkers[i] in readFile(dir / "README.txt"),
    host & " kit has the wrong README"

  writeFile(manifestPath, manifests[i])
  writeFile(usage, runner.replace("\r\n", "\n").replace("\n", "\r\n"))
  doAssert readFile(bas).endsWith(readFile(usage)),
    host & " HostCheck.bas lacks the VBA runner"
  doAssert parseJson(manifests[i])["host"].getStr == host
  runTool(tool, dll, "--manifest", manifestPath, "--bas", bas, "--usage", usage).expectResultOk

  check(dll, manifestPath, "hcNumber", "[3,4]", """{"status":0,"result":7}""")
  check(dll, manifestPath, "hcText", "[]", """{"status":0,"result":"hello, Jörg"}""")
  check(dll, manifestPath, "hcList", "[[1,2]]", """{"status":0,"result":[2.0,4.0]}""")
  check(
    dll, manifestPath, "hcTable", "[]",
    """{"status":0,"result":[[1.0,2.0],[3.0,4.0]]}""",
  )
  check(dll, manifestPath, "hcCell", "[false]", """{"status":0,"result":true}""")
  check(
    dll, manifestPath, "hcWriteBack", "[4]",
    """{"status":0,"result":9,"writeBack":{"value":9.0}}""",
  )
  check(dll, manifestPath, "hcSub", "[]", """{"status":0,"result":null}""")
  check(dll, manifestPath, "hcDefault", "[5]", """{"status":0,"result":10}""")
  check(
    dll, manifestPath, "hcError", "[]",
    """{"status":2,"error":"hcError: HostCheck raised on purpose"}""", 1,
  )
