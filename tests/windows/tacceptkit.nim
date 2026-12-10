## Under Wine: the staged Excel acceptance kit. `nim acceptanceKit` runs at compile time into
## this test's own folder (never `dist/`) and must pass its own check of the zip and the
## workbook; then, under Wine, the staged DLLs behave as their rows expect: MyLib, Accept,
## AcceptNext and Stale load, Bits.dll is refused with error 193, Gone.dll is absent,
## Accept answers `first` and AcceptNext `next`, Accept's `kit` names the commit KIT.txt names,
## and the staged Stale.bas names a symbol the staged Stale.dll lacks.
## Saw fail first: with zipkit.py's `check` left out of its `main` (the kit staged and zipped
## unchecked), `kit_checked` failed; with the staged Stale.bas taken from the build of the
## older `ping`, `stale_module` failed.
import std/[assertions, dynlib, json, os, strutils]
import winim/inc/[objbase, windef]
import formhelp

proc buildKit(dir: string): string {.compileTime.} =
  ## The output of `nim acceptanceKit dir`, run in the project folder.
  let nim = quoteShell(getCurrentCompilerExe())
  let (output, code) = gorgeEx("cd " & quoteShell(root) & " && " & nim &
    " --hints:off acceptanceKit " & quoteShell(dir))
  doAssert code == 0, "nim acceptanceKit failed:\n" & output
  output

const
  kitDir = outDir & "/kit"
  kitLog = buildKit(kitDir)
  acceptJson = staticRead(kitDir & "/build/Accept.json")
  staleJson = staticRead(kitDir & "/build/Stale.json")
  staleBas = staticRead(kitDir & "/NimAccept/modules/Stale.bas")
  kitText = staticRead(kitDir & "/NimAccept/KIT.txt")

proc LoadLibraryW(name: WideCString): HMODULE {.stdcall, dynlib: "kernel32.dll",
  importc.}
proc GetLastError(): DWORD {.stdcall, dynlib: "kernel32.dll", importc.}

type NoArg = proc (r: Out): Status {.stdcall.}

let staged = getAppDir() / "kit" / "NimAccept"
var r: VARIANT

proc textCall(f: Fixture; name: string): string =
  doAssert load[NoArg](f, name)(addr r) == 0
  result = textOf(r)
  clear(r)

block kit_checked:
  # The task's own check ran and said which readers read the modules back.
  doAssert "zipkit.py: checked " in kitLog, kitLog
  doAssert "zipkit.py: modules read back by readbook.py" in kitLog, kitLog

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
    if at >= 0 and not line.continuesWith("nimvba_", at + 7): # not the library's own exports
      aliases.add line[at + 7 ..< line.find('"', at + 7)]
  doAssert aliases.len == 1, $aliases
  doAssert stale.lib.symAddr(aliases[0]) == nil, "Stale.dll exports " & aliases[0]
  doAssert parseJson(staleJson)["exports"].len == 1
