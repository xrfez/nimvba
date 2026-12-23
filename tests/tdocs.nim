## Every exported name of every module under `src/` and `tools/` has a doc comment: `nim
## jsondoc` lists none without a description. Each module is read twice, natively and as for
## Windows, so the names in both sides of a `when defined(windows)` are seen.
## Saw fail first: without the doc comment of `ExportTypes`, `src/nimvba/types.nim` was
## listed with that name, natively and for Windows.

import std/[algorithm, assertions, json, os, osproc, sequtils, strutils]

let
  root = currentSourcePath().parentDir.parentDir
  scratch = getTempDir() / "nimvba-tdocs-" & $getCurrentProcessId()
  output = scratch / "module.json"
  modules = sorted(
    ["src", "tools"].mapIt(toSeq(walkDirRec(root / it))).concat.filterIt(
      it.endsWith(".nim")
    )
  )

doAssert modules.len > 0, "no module found under " & root
createDir(scratch)
var undocumented: seq[string]
for module in modules:
  for (label, flags) in [("native", ""), ("windows", "--os:windows --cpu:amd64")]:
    let (log, code) = execCmdEx(
      quoteShell(getCurrentCompilerExe()) & " jsondoc --hints:off --warnings:off " &
        flags & " --nimcache:" & quoteShell(scratch / "cache") & " -o:" &
        quoteShell(output) & " " & quoteShell(module)
    )
    doAssert code == 0, module & " (" & label & "):\n" & log
    for entry in parseFile(output)["entries"]:
      if entry{"description"}.getStr.len == 0:
        undocumented.add module.relativePath(root) & ":" & $entry["line"].getInt & " " &
          entry["name"].getStr & " (" & label & ")"
removeDir(scratch)
doAssert undocumented.len == 0,
  "exported without a doc comment:\n" & undocumented.join("\n")
