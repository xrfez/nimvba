## `nim docs` deletes only the folder `htmldocs` beside `config.nims`, whatever the
## working directory. A symlink, or a path that exists and is not a folder, stops
## the task with one line naming that path and deletes nothing. From a subdirectory
## the pages are built in that folder; a `htmldocs` in the subdirectory is left alone.
## Saw fail first: relative `"htmldocs"` and `rmDir` after `dirExists` followed a
## symlink and deleted the target file (`deleted .../secret.txt`; `Not a directory`).
## Saw fail first: a failing assertion left its scratch folder behind; `defer` removes it.
## Not on Windows: the fixture is a POSIX symlink, and the kind check uses `[ -L ]`.

import std/[assertions, os, osproc, strutils]

proc runDocs(dir: string): tuple[output: string, exitCode: int] =
  execCmdEx(quoteShell(getCurrentCompilerExe()) & " docs", workingDir = dir)

proc nonEmptyLines(output: string): seq[string] =
  for line in output.strip.splitLines:
    if line.len > 0:
      result.add line

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  # Outside the project: Nim loads a parent config.nims, and the runner's temp dir is inside it.
  let scratch = "/tmp" / "nimvba-tdocsoutdir-" & $getCurrentProcessId()
  let proj = scratch / "proj"
  let outDir = proj / "htmldocs"
  removeDir(scratch)
  defer:
    removeDir(scratch)
  createDir(proj / "src" / "nimvba")
  createDir(proj / "tools")
  copyFile(root / "config.nims", proj / "config.nims")
  copyFile(root / "tools" / "zigcommand.nim", proj / "tools" / "zigcommand.nim")
  writeFile(proj / "src" / "nimvba.nim", "## Probe.\nproc hello*() = discard\n")
  writeFile(
    proj / "src" / "nimvba" / "piece.nim", "## Probe piece.\nproc piece*() = discard\n"
  )
  writeFile(proj / "tools" / "doclinks.nim", "quit 0\n")

  block symlink:
    let target = scratch / "target"
    createDir(target)
    let secret = target / "secret.txt"
    writeFile(secret, "keep\n")
    createSymlink(target, outDir)
    let (output, code) = runDocs(proj)
    doAssert fileExists(secret), "deleted " & secret & "\n" & output
    doAssert readFile(secret) == "keep\n", output
    let lines = nonEmptyLines(output)
    doAssert code != 0 and lines.len == 1 and outDir in lines[0] and
      "is a link or a placeholder, not a plain folder" in lines[0], output
    doAssert symlinkExists(outDir), "removed the symlink\n" & output
    removeFile(outDir)

  block notAFolder:
    writeFile(outDir, "keep\n")
    let (output, code) = runDocs(proj)
    doAssert readFile(outDir) == "keep\n", "replaced a non-folder\n" & output
    let lines = nonEmptyLines(output)
    doAssert code != 0 and lines.len == 1 and outDir in lines[0] and
      "not a folder" in lines[0], output
    removeFile(outDir)

  block absentFromProject:
    let (output, code) = runDocs(proj)
    doAssert code == 0, output
    doAssert fileExists(outDir / "nimvba.html"), output
    doAssert fileExists(outDir / "piece.html"), output
    doAssert fileExists(outDir / "theindex.html"), output

  block emptyFolder:
    removeDir(outDir)
    createDir(outDir)
    let (output, code) = runDocs(proj)
    doAssert code == 0, output
    doAssert fileExists(outDir / "theindex.html"), output

  block folderWithFiles:
    writeFile(outDir / "old.txt", "old\n")
    let (output, code) = runDocs(proj)
    doAssert code == 0, output
    doAssert not fileExists(outDir / "old.txt"), "left a file in htmldocs\n" & output
    doAssert fileExists(outDir / "nimvba.html"), output

  block subfolder:
    let sub = proj / "sub"
    createDir(sub / "htmldocs")
    let decoy = sub / "htmldocs" / "decoy.txt"
    writeFile(decoy, "decoy\n")
    writeFile(outDir / "marker.txt", "marker\n")
    let (output, code) = runDocs(sub)
    doAssert readFile(decoy) == "decoy\n",
      "subdirectory htmldocs was deleted\n" & output
    doAssert not fileExists(sub / "htmldocs" / "nimvba.html"), output
    doAssert code == 0, "from a subdirectory: " & output
    doAssert not fileExists(outDir / "marker.txt"),
      "did not empty project htmldocs\n" & output
    doAssert fileExists(outDir / "nimvba.html"), output
    doAssert fileExists(outDir / "piece.html"), output
    doAssert fileExists(outDir / "theindex.html"), output

when isMainModule:
  main()
