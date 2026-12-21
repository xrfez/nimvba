## Word runs the VBA. Check the runner text and the kit's output setting here.
## Saw fail first with the fixed DLL name length, no completion message and no
## rejection of an empty output folder. Removing the FAIL check broke the tally.
import std/[assertions, os, osproc, strtabs, strutils]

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
  let cmd = quoteShellCommand([getCurrentCompilerExe(), "--skipParentCfg:on",
    "--hints:off", "hostcheckKit", "word"])
  let (log, code) = execCmdEx(cmd, workingDir = root, env = env)
  doAssert code == 2 and "nim hostcheckKit: NIMVBA_KIT_OUT is empty" in log,
    "empty kit output was not refused: " & log
