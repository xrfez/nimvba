## Check the kit task, the runner text and the instructions for each host.
## Saw fail first with the fixed DLL name length, no completion message and no
## rejection of an empty output folder. Removing the FAIL check broke the tally.
## With the Word-only kit task the three new hosts gave its usage error.
import std/[assertions, algorithm, os, osproc, strtabs, strutils, tempfiles]

const root = currentSourcePath().parentDir.parentDir
let runner = readFile(root / "examples/hostcheck/runner.bas").replace("\r\n", "\n")

block reportFolder:
  doAssert "Left$(path, InStrRev(path, \"\\\", length))" in runner,
    "report path must use the last backslash"

block summary:
  doAssert runner.count("MsgBox ") == 1 and
    "Next row\n    MsgBox written & \" rows written, \" & failed & \" failed.\" & vbCrLf & report" in
    runner, "expected one completion message with row count, failures and report path"
  doAssert "stream.Close\n        written = written + 1" in runner
  doAssert "If outcome = \"FAIL\" Then failed = failed + 1" in runner,
    "count only failed rows"

block emptyOutput:
  let env = newStringTable(modeCaseSensitive)
  for key, value in envPairs():
    env[key] = value
  env["NIMVBA_KIT_OUT"] = ""
  # A copy of config.nims in a temporary folder: with the guard broken, the kit is written
  # there (or the build fails there), never into <repo>/word.
  let folder = createTempDir("hostcheck empty ", "")
  defer:
    removeDir(folder)
  copyFile(root / "config.nims", folder / "config.nims")
  createDir(folder / "tools")
  copyFile(root / "tools/zigcommand.nim", folder / "tools/zigcommand.nim")
  createDir(folder / "src" / "nimvba")
  copyFile(
    root / "src" / "nimvba" / "hosts.nim", folder / "src" / "nimvba" / "hosts.nim"
  )
  let cmd =
    @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", "hostcheckKit"]
  for host in ["word", "access", "powerpoint", "outlook"]:
    let (log, code) =
      execCmdEx(quoteShellCommand(cmd & host), workingDir = folder, env = env)
    doAssert code == 2 and "nim hostcheckKit: NIMVBA_KIT_OUT is empty" in log,
      host & " did not reach the output check: " & log
  for args in [
    newSeq[string](), @["excel"], @["other"], @["bogus"], @["word", "access"]
  ]:
    let (log, code) =
      execCmdEx(quoteShellCommand(cmd & args), workingDir = folder, env = env)
    doAssert code == 2 and
      "usage: nim hostcheckKit word|access|powerpoint|outlook" in log,
      "hostcheckKit accepted " & $args & ": " & log

block kitHostsComeFromVbaHost:
  ## Saw fail first: config.nims listed `word|access|powerpoint|outlook` itself.
  doAssert "word|access|powerpoint|outlook" notin readFile(root / "config.nims"),
    "hostcheckKit keeps its own host list"

block kitReadme:
  ## Saw fail first: Outlook step 1 said to enable macros and reopen if asked, which
  ## its default setting never does. Also saw fail first: step 1 set "Notifications
  ## for all macros" and restarted Outlook but did not say to choose "Enable Macros"
  ## in the security notice. Also saw fail first: step 1 said the notice appears as
  ## the VBA project loads, not when the VBA editor is opened (Alt+F11).
  for (file, hostSetup, runFrom) in [
    ("README.txt", ".docm", "Macros dialog"),
    ("README.access.txt", ".accdb", "Immediate window"),
    ("README.powerpoint.txt", ".pptm", "Macros dialog"),
    ("README.outlook.txt", "%APPDATA%\\Microsoft\\Outlook", "VBA editor"),
  ]:
    let readme =
      "\n" & readFile(root / "examples/hostcheck" / file).replace("\r\n", "\n")
    var starts: seq[int]
    for step in 1 .. 5:
      doAssert readme.count("\n" & $step & ". ") == 1, file & " must have step " & $step
      starts.add readme.find("\n" & $step & ". ")
    doAssert starts == sorted(starts), file & " steps are out of order"
    let step1 = readme[starts[0] ..< starts[1]]
    if file == "README.outlook.txt":
      for words in [
        hostSetup, "File > Options > Trust Center",
        "Trust Center Settings > Macro Settings", "Notifications for all macros",
        "disables unsigned macros without asking", "restart Outlook", "security notice",
        "Alt+F11", "Enable Macros",
      ]:
        doAssert words in step1, file & " step 1 lacks " & words
    else:
      for words in [hostSetup, "Enable macros", "reopen"]:
        doAssert words in step1, file & " step 1 lacks " & words
    let step2 = readme[starts[1] ..< starts[2]]
    for words in ["HostCheck.bas", "Import File", "Debug > Compile"]:
      doAssert words in step2, file & " step 2 lacks " & words
    doAssert runFrom in readme[starts[2] ..< starts[3]],
      file & " step 3 lacks " & runFrom
    doAssert "completion message" in readme[starts[3] ..< starts[4]],
      file & " step 4 must describe the completion message"
