## The steps a test takes on the host while it compiles. On Windows `gorgeEx` starts a program
## with no shell, so a line cannot change folder, set a variable, copy or make a temporary
## folder; and `gorgeEx` itself takes no working folder or environment. The procs here build
## this file for the host and run it, and the program does the step with the standard library.
import std/[assertions, compilesettings, os, osproc, strtabs, strutils, tempfiles]

proc hostRun(
    args: openArray[string]
): tuple[output: string, exitCode: int] {.compileTime.} =
  ## Builds this file for the host and runs it with `args`.
  # The name ends in .exe on every host: Windows needs that, and Linux does not care.
  let
    outDir = querySetting(SingleValueSetting.outDir)
    tool = outDir & "/hostrun.exe"
    build = gorgeEx(
      quoteShell(getCurrentCompilerExe()) & " c --hints:off --warnings:off" &
        " --nimcache:" & quoteShell(outDir & "/hostrun-cache") & " -o:" &
        quoteShell(tool) & " " & quoteShell(currentSourcePath())
    )
  doAssert build.exitCode == 0, "hostrun did not build:\n" & build.output
  var cmd = quoteShell(tool)
  for arg in args:
    cmd.add " " & quoteShell(arg)
  gorgeEx(cmd)

proc runIn*(
    dir: string, command: openArray[string], env: openArray[string] = []
): tuple[output: string, exitCode: int] {.compileTime.} =
  ## Runs the program `command[0]` with the arguments after it in the folder `dir`, with each
  ## `NAME=value` of `env` added to its environment. Returns what it printed and its exit code.
  var args = @["run", dir]
  args.add env
  args.add "--"
  args.add command
  hostRun(args)

proc hostStep(args: openArray[string]): string {.compileTime.} =
  let (output, code) = hostRun(args)
  doAssert code == 0, "hostrun " & args.join(" ") & " failed:\n" & output
  output.strip

proc tempFolder*(prefix: string): string {.compileTime.} =
  ## A new folder under the system temporary folder.
  hostStep(["temp", prefix])

proc copyFiles*(source, dest: string, names: openArray[string]) {.compileTime.} =
  ## Copies the files `names` from the folder `source` into `dest`, making `dest` if needed.
  var args = @["copy", source, dest]
  args.add names
  discard hostStep(args)

proc removeFolder*(dir: string) {.compileTime.} =
  ## Removes the folder `dir` and all it holds.
  discard hostStep(["remove", dir])

when isMainModule:
  let args = commandLineParams()
  case args[0]
  of "run":
    let split = args.find("--")
    var env = newStringTable(modeCaseSensitive)
    for name, value in envPairs():
      env[name] = value
    for pair in args[2 ..< split]:
      let at = pair.find('=')
      env[pair[0 ..< at]] = pair[at + 1 .. ^1]
    let child = startProcess(
      args[split + 1],
      workingDir = args[1],
      args = args[split + 2 .. ^1],
      env = env,
      options = {poUsePath, poStdErrToStdOut, poParentStreams},
    )
    let code = child.waitForExit
    child.close
    quit code
  of "temp":
    echo createTempDir(args[1], "")
  of "copy":
    createDir(args[2])
    for name in args[3 .. ^1]:
      copyFile(args[1] / name, args[2] / name)
  of "remove":
    removeDir(args[1])
  else:
    quit "hostrun: unknown step " & args[0]
