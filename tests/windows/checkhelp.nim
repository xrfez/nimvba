## Shared by the tests of `nimvbacheck`: builds the tool and the DLLs it checks at compile
## time, runs the tool and reads its one JSON object.
import std/[assertions, compilesettings, json, os, osproc, strutils]
import ../../tools/nimvbacheck/retry

proc parent(path: string): string =
  ## The directory of `path` with either separator: at compile time the os module uses the
  ## target's separator, not the host's.
  path[0 ..< max(path.rfind('/'), path.rfind('\\'))]

const
  root* = currentSourcePath().parent.parent.parent
  outDir* = querySetting(SingleValueSetting.outDir)
  crossBuild = "--os:windows" in querySetting(SingleValueSetting.commandLine)

proc build*(src, output, flags: string): string {.compileTime.} =
  ## Builds `src` (relative to the root) as `<outDir>/<output>` and returns `output`.
  let nim = quoteShell(getCurrentCompilerExe())
  var cmd = nim & " c --hints:off --warnings:off " & flags
  if crossBuild:
    let (lines, code) =
      gorgeEx("cd " & quoteShell(root) & " && " & nim & " --hints:off winFlags")
    doAssert code == 0, lines
    for flag in lines.splitLines:
      if flag.len > 0:
        cmd.add " " & quoteShell(flag)
  when defined(release) or defined(danger):
    cmd.add " -d:release"
  cmd.add " --path:" & quoteShell(root & "/src") & " --path:" &
    quoteShell(root & "/deps/winim") & " --nimcache:" &
    quoteShell(outDir & "/" & output & "-cache") & " -o:" &
    quoteShell(outDir & "/" & output) & " " & quoteShell(root & "/" & src)
  let (log, code) = gorgeEx(cmd)
  doAssert code == 0, "build failed:\n" & cmd & "\n" & log
  output

type Outcome* = object
  code*: int
  text*: string ## the whole standard output
  json*: JsonNode

proc runTool*(tool: string, args: varargs[string]): Outcome =
  ## Runs `tool`, the tool's file beside the test; its standard output must be one JSON
  ## object. Error 1359 from starting the tool is tried again: Wine returns it while the
  ## previous tool's job is torn down.
  let cmd = quoteShellCommand(@[getAppDir() / tool] & @args)
  var output = ""
  var code = 0
  for attempt in 1 .. startAttempts:
    try:
      (output, code) = execCmdEx(cmd, options = {poUsePath})
      break
    except OSError as e:
      if e.errorCode != int32(errorInternalError) or attempt == startAttempts:
        raise
      stderr.writeLine getAppFilename().splitFile.name &
        ": start of the tool retried after error 1359 (attempt " & $attempt & ")"
      sleep(startRetryPauseMs)
  let j =
    try:
      parseJson(output)
    except JsonParsingError:
      raiseAssert "not one JSON object from " & cmd & ":\n" & output
  doAssert j.kind == JObject, cmd & ": " & output
  Outcome(code: code, text: output, json: j)

proc messages*(o: Outcome): string =
  ## Every error message, one per line.
  for e in o.json{"errors"}.getElems:
    result.add e["message"].getStr & "\n"

proc expectError*(o: Outcome, code: int, parts: varargs[string]) =
  doAssert o.code == code, "exit " & $o.code & ", expected " & $code & ": " & $o.json
  doAssert not o.json["ok"].getBool, $o.json
  let text = o.messages
  for p in parts:
    doAssert p in text, "no \"" & p & "\" in:\n" & text

proc expectResultOk*(o: Outcome) =
  doAssert o.code == 0 and o.json["ok"].getBool, $o.json
