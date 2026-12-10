## Repeat-call test for the `nimvbaInit` and `nimvbaDeinit` exports of `nimvbaSetup`, on a
## shared library built here that keeps a module-level table filled through an export.
## Calling NimMain on every `nimvbaInit` empties the table on the second call. A started
## flag that module initialisation resets (a top-level `started = false` after its
## declaration) lets a direct NimMain clear it, so the next `nimvbaInit` runs NimMain again.

import std/[assertions, dynlib, os, osproc, strutils]

const fixture = """
import std/tables
import nimvba/init

nimvbaSetup()

proc NimMain() {.cdecl, importc.}

var moduleInits {.noinit.}: int # NimMain runs this file's top level but never resets it
inc moduleInits
var entries = initTable[string, int]()

proc addEntry(key: cstring): cint {.exportc, dynlib, cdecl, raises: [].} =
  entries[$key] = entries.len
  entries.len.cint

proc entryCount(): cint {.exportc, dynlib, cdecl, raises: [].} =
  entries.len.cint

proc initCount(): cint {.exportc, dynlib, cdecl, raises: [].} =
  moduleInits.cint

proc rerunNimMain() {.exportc, dynlib, cdecl.} =
  NimMain()
"""

type
  Lifecycle = proc() {.stdcall, gcsafe, raises: [].}
  AddEntry = proc(key: cstring): cint {.cdecl, gcsafe, raises: [].}
  Query = proc(): cint {.cdecl, gcsafe, raises: [].}
  Rerun = proc() {.cdecl, gcsafe, raises: [].}

proc load[T](lib: LibHandle; name: string): T =
  let p = lib.symAddr(name)
  doAssert p != nil, "the library exports " & name
  cast[T](p)

proc main() =
  let fx = getTempDir() / "nimvba tinit-" & $getCurrentProcessId()
  removeDir(fx)
  createDir(fx)
  let root = currentSourcePath().parentDir.parentDir
  let src = fx / "initlib.nim"
  let path = fx / DynlibFormat % "initlib"
  writeFile(src, fixture)
  # The nested build has a private cache and accepts optional NIM_TEST_FLAGS.
  let (cout, ccode) = execCmdEx(quoteShell(getCurrentCompilerExe()) &
    " c --hints:off --warnings:off --app:lib --noMain --mm:orc " & getEnv("NIM_TEST_FLAGS") &
    " --path:" & quoteShell(root / "src") & " --path:" & quoteShell(root / "deps" / "winim") &
    " --nimcache:" & quoteShell(fx / "cache") & " -o:" & quoteShell(path) & " " &
    quoteShell(src))
  doAssert ccode == 0, cout

  let lib = loadLib(path)
  doAssert lib != nil, "load " & path
  let init = load[Lifecycle](lib, "nimvbaInit")
  let deinit = load[Lifecycle](lib, "nimvbaDeinit")
  let addEntry = load[AddEntry](lib, "addEntry")
  let entryCount = load[Query](lib, "entryCount")
  let initCount = load[Query](lib, "initCount")
  let rerunNimMain = load[Rerun](lib, "rerunNimMain")

  block repeatInitKeepsState:
    init()
    doAssert initCount() == 1, "the first nimvbaInit runs NimMain"
    for key in ["a", "b", "c"]:
      discard addEntry(key)
    init()
    doAssert entryCount() == 3,
      "a second nimvbaInit keeps 3 entries, got " & $entryCount()
    doAssert initCount() == 1, "a second nimvbaInit skips NimMain, got " & $initCount()
    doAssert addEntry("d") == 4, "calls after a second nimvbaInit work"

  block initAfterDeinitKeepsState:
    deinit()
    doAssert entryCount() == 4, "nimvbaDeinit keeps 4 entries, got " & $entryCount()
    doAssert addEntry("e") == 5, "calls after nimvbaDeinit work"
    init()
    doAssert entryCount() == 5,
      "nimvbaInit after nimvbaDeinit keeps 5 entries, got " & $entryCount()
    doAssert initCount() == 1,
      "nimvbaInit after nimvbaDeinit skips NimMain, got " & $initCount()
    doAssert addEntry("f") == 6, "calls after nimvbaDeinit and nimvbaInit work"

  block startedFlagSurvivesNimMain:
    rerunNimMain()
    doAssert initCount() == 2, "the direct NimMain ran the initialisers"
    init()
    doAssert initCount() == 2,
      "nimvbaInit after a direct NimMain skips NimMain, got " & $initCount()

  removeDir(fx)

main()
