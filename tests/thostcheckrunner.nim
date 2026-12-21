## Word runs the VBA. Check the runner text and the kit's output setting here.
## Saw fail first with the fixed DLL name length, no completion message and no
## rejection of an empty output folder. Removing the FAIL check broke the tally.
import std/[assertions, algorithm, os, osproc, strtabs, strutils, tempfiles]

const root = currentSourcePath().parentDir.parentDir
let runner = readFile(root / "examples/hostcheck/runner.bas").replace("\r\n", "\n")

block reportFolder:
  doAssert "Left$(path, InStrRev(path, \"\\\", length))" in runner,
    "report path must use the last backslash"

block summary:
  doAssert runner.count("MsgBox ") == 1 and
    "Next row\n    MsgBox written & \" rows written, \" & failed & \" failed.\" & vbCrLf & report" in
        runner,
    "expected one completion message with row count, failures and report path"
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
  defer: removeDir(folder)
  copyFile(root / "config.nims", folder / "config.nims")
  createDir(folder / "tools")
  copyFile(root / "tools/zigcommand.nim", folder / "tools/zigcommand.nim")
  let cmd = quoteShellCommand([getCurrentCompilerExe(), "--skipParentCfg:on",
    "--hints:off", "hostcheckKit", "word"])
  let (log, code) = execCmdEx(cmd, workingDir = folder, env = env)
  doAssert code == 2 and "nim hostcheckKit: NIMVBA_KIT_OUT is empty" in log,
    "empty kit output was not refused: " & log

block kitReadme:
  let readme = "\n" & readFile(root / "examples/hostcheck/README.txt").replace("\r\n", "\n")
  var starts: seq[int]
  for step in 1 .. 5:
    doAssert readme.count("\n" & $step & ". ") == 1, "README step " & $step & " not exactly once"
    starts.add readme.find("\n" & $step & ". ")
  doAssert starts == sorted(starts), "README steps are out of order"
  let step2 = readme[starts[1] ..< starts[2]]
  for words in ["HostCheck.bas", "Import File", "Debug > Compile"]:
    doAssert words in step2, "step 2 lacks " & words
  doAssert "completion message" in readme[starts[3] ..< starts[4]],
    "step 4 must describe the completion message"
