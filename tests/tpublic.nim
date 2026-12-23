## `import nimvba` gives an author `vbaExport`, `vbaFormula`, `vbaMap` and `Cell` with its kinds,
## constructors and `toNumber`, and nothing of the rest of the library. `publicsurface` (an
## author's module) and `publiccontrol` are compiled with `nim check`, natively and as a
## Windows library, so no Windows C compiler is needed.
## Saw fail first: with `nimvba` also exporting every module of the library, `publicsurface`
## failed on each hidden name. Without `vbaFormula` in `nimvba`'s `export`, `publicsurface`
## fails on its use of it.

import std/[assertions, os, osproc]

let
  tests = currentSourcePath().parentDir
  root = tests.parentDir
  scratch = getTempDir() / "nimvba-tpublic-" & $getCurrentProcessId()

createDir(scratch)
for file in ["publicsurface", "publiccontrol"]:
  for (label, flags) in [
    ("native", ""), ("windows", "--os:windows --cpu:amd64 --app:lib")
  ]:
    let (output, code) = execCmdEx(
      quoteShell(getCurrentCompilerExe()) & " check --hints:off --warnings:off " & flags &
        " --path:" & quoteShell(root / "src") & " --path:" &
        quoteShell(root / "deps" / "winim") & " --nimcache:" &
        quoteShell(scratch / file & "-" & label) & " " &
        quoteShell(tests / file & ".nim")
    )
    doAssert code == 0, file & " (" & label & "):\n" & output
removeDir(scratch)
