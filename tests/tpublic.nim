## `import nimvba` gives an author `vbaExport`, `vbaFormula`, `vbaMap` and `Cell` with its kinds,
## constructors, equality, error codes, `toNumber` and `tryNumber`. `publicsurface` (an
## author's module) and `publiccontrol` are compiled with `nim check`, natively and as a
## Windows library, so no Windows C compiler is needed.
## Saw fail first: with `nimvba` also exporting every module of the library, `publicsurface`
## failed on each hidden name. Without `vbaFormula` in `nimvba`'s `export`, `publicsurface`
## fails on its use of it.
## A second import of `cell` from `marshal` made the author's Windows build emit
## "Hint: duplicate import of 'cell'".

import std/[assertions, os, osproc, strutils]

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
      quoteShell(getCurrentCompilerExe()) & " check --hints:on --warnings:off " & flags &
        " --path:" & quoteShell(root / "src") & " --path:" &
        quoteShell(root / "deps" / "winim") & " --nimcache:" &
        quoteShell(scratch / file & "-" & label) & " " &
        quoteShell(tests / file & ".nim")
    )
    doAssert code == 0, file & " (" & label & "):\n" & output
    doAssert "Hint: duplicate import of 'cell'" notin output,
      file & " (" & label & "):\n" & output
removeDir(scratch)
