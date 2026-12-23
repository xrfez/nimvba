## Under Wine: the staged Excel acceptance kit. `nim acceptanceKit` runs at compile time twice,
## with NIMVBA_KIT_OUT set to this test's own folder and to a new folder under the system temp
## directory (outside the project), removed afterwards; each build must pass its own check of the zip
## and the workbook. Then, under Wine, the staged DLLs behave as their rows expect: MyLib, Accept,
## AcceptNext and Stale load, Bits.dll is refused with error 193, Gone.dll is absent,
## Accept answers `first` and AcceptNext `next`, Accept's `kit` names the commit KIT.txt names,
## and the staged Stale.bas names a symbol the staged Stale.dll lacks.
## Saw fail first: with zipkit.py's `check` left out of its `main` (the kit staged and zipped
## unchecked), `kit_checked` failed; with the staged Stale.bas taken from the build of the
## older `ping`, `stale_module` failed; with config.nims ignoring NIMVBA_KIT_OUT (the kit written
## to dist/ instead), `checkOutside` failed at compile time (no kit in the temp folder); with
## the argument guard removed alone, `kit_refusals` failed (the kit was built instead), and with
## the empty-variable guard removed alone, it failed the same way.
## The program starts and the temp folder go through `hostrun.nim`, which needs no shell line.
## Saw fail first: with NIMVBA_KIT_OUT not added to the environment, `checkOutside` failed;
## with the exit code of the started program dropped, `kitRefused` failed.
import std/[assertions, dynlib, json, os, strutils]
import winim/inc/[objbase, windef]
import formhelp, hostrun

proc acceptanceKit(
    env: string, args: openArray[string]
): tuple[output: string, exitCode: int] {.compileTime.} =
  ## `nim acceptanceKit args`, run in the project folder with NIMVBA_KIT_OUT set to `env`.
  ## `--skipParentCfg:on` matters only in a git worktree nested inside the main checkout:
  ## no test in a flat clone fails without it.
  runIn(
    root,
    @[getCurrentCompilerExe(), "--skipParentCfg:on", "--hints:off", "acceptanceKit"] &
      @args,
    ["NIMVBA_KIT_OUT=" & env],
  )

proc buildKit(dir: string): string {.compileTime.} =
  ## The output of a kit build into `dir`.
  let (output, code) = acceptanceKit(dir, [])
  doAssert code == 0, "nim acceptanceKit failed:\n" & output
  output

proc checkOutside(dir, log: string): bool {.compileTime.} =
  ## The build into `dir` says it checked its zip and wrote the kit's files there. The paths
  ## join with `/`: at compile time `/` uses the target's separator, not the host's.
  doAssert "zipkit.py: checked " in log, log
  doAssert fileExists(dir & "/NimAccept/Acceptance.xlsm"), dir
  doAssert fileExists(dir & "/NimAccept-Excel.zip"), dir
  true

proc kitRefused(
    env: string, args: openArray[string], text: string
): bool {.compileTime.} =
  ## True when `nim acceptanceKit args` with NIMVBA_KIT_OUT set to `env` exits with 2 and
  ## prints `text`.
  let (output, code) = acceptanceKit(env, args)
  doAssert code == 2 and text in output,
    "nim acceptanceKit " & args.join(" ") & " was not refused with '" & text & "':\n" &
      output
  true

const
  kitDir = outDir & "/kit"
  kitLog = buildKit(kitDir)
  outsideDir = tempFolder("nimvba-kit-")
  outsideLog = buildKit(outsideDir)
  outsideChecked = checkOutside(outsideDir, outsideLog)
  acceptJson = staticRead(kitDir & "/build/Accept.json")
  staleJson = staticRead(kitDir & "/build/Stale.json")
  staleBas = staticRead(kitDir & "/NimAccept/modules/Stale.bas")
  kitText = staticRead(kitDir & "/NimAccept/KIT.txt")
  argumentRefused =
    kitRefused("dist", ["README.md"], "give no argument; set NIMVBA_KIT_OUT")
  emptyVariableRefused = kitRefused("", [], "NIMVBA_KIT_OUT is empty")

static:
  removeFolder(outsideDir)

proc LoadLibraryW(
  name: WideCString
): HMODULE {.stdcall, dynlib: "kernel32.dll", importc.}

proc GetLastError(): DWORD {.stdcall, dynlib: "kernel32.dll", importc.}

type NoArg = proc(r: Out): Status {.stdcall.}

let staged = getAppDir() / "kit" / "NimAccept"
var r: VARIANT

proc textCall(f: Fixture, name: string): string =
  doAssert load[NoArg](f, name)(addr r) == 0
  result = textOf(r)
  clear(r)

block kit_checked:
  # The task's own check ran and said which readers read the modules back.
  doAssert "zipkit.py: checked " in kitLog, kitLog
  doAssert "zipkit.py: modules read back by readbook.py" in kitLog, kitLog

block kit_outside_project:
  # The build into the temp folder, outside the project, wrote its kit there and passed its check.
  doAssert outsideChecked

block kit_refusals:
  # A folder argument and an empty NIMVBA_KIT_OUT are errors, each with its own message.
  doAssert argumentRefused and emptyVariableRefused

block dlls_load:
  for name in ["MyLib.dll", "Accept.dll", "AcceptNext.dll", "Stale.dll"]:
    doAssert LoadLibraryW(newWideCString(staged / name)) != 0, name & " did not load"
  doAssert LoadLibraryW(newWideCString(staged / "Bits.dll")) == 0, "Bits.dll loaded"
  doAssert GetLastError() == 193, "Bits.dll: error " & $GetLastError()
  doAssert not fileExists(staged / "Gone.dll")
  doAssert fileExists(staged / "modules" / "Gone.bas")

block versions_and_commit:
  let accept = openFixture(staged / "Accept.dll", acceptJson)
  let next = openFixture(staged / "AcceptNext.dll", acceptJson)
  doAssert textCall(accept, "version") == "first"
  doAssert textCall(next, "version") == "next"
  var commit = ""
  for line in kitText.splitLines:
    if line.startsWith("commit "):
      commit = line
  doAssert commit.len > "commit ".len, kitText
  let kit = textCall(accept, "kit")
  doAssert kit.startsWith(commit & ", built "), kit & " vs " & commit
  doAssert textCall(next, "kit") == kit

block stale_module:
  # The staged Stale.bas binds a symbol of the newer `ping`, which Stale.dll lacks.
  let stale = openFixture(staged / "Stale.dll", staleJson)
  var aliases: seq[string]
  for line in staleBas.splitLines:
    let at = line.find("Alias \"")
    if at >= 0 and not line.continuesWith("nimvba_", at + 7):
      # not the library's own exports
      aliases.add line[at + 7 ..< line.find('"', at + 7)]
  doAssert aliases.len == 1, $aliases
  doAssert stale.lib.symAddr(aliases[0]) == nil, "Stale.dll exports " & aliases[0]
  doAssert parseJson(staleJson)["exports"].len == 1
