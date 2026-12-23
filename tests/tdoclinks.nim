## `tools/doclinks.nim`, which `nim docs` runs: it fails on a relative link or source whose
## file or fragment is missing, and on a folder with no page, and passes links that resolve.
## Saw fail first: with the exit on dead links removed, every `dead` case exited 0.

import std/[assertions, os, osproc, strutils]

let
  root = currentSourcePath().parentDir.parentDir
  scratch = getTempDir() / "nimvba-tdoclinks-" & $getCurrentProcessId()
  tool = scratch / "doclinks".addFileExt(ExeExt)

createDir(scratch)
let (log, code) = execCmdEx(
  quoteShell(getCurrentCompilerExe()) & " c --hints:off --warnings:off --nimcache:" &
    quoteShell(scratch / "cache") & " -o:" & quoteShell(tool) & " " &
    quoteShell(root / "tools" / "doclinks.nim")
)
doAssert code == 0, log

proc check(name, body: string): tuple[output: string, exitCode: int] =
  ## The tool's answer for a folder holding `b.html` and, with `body`, `sub/a.html`.
  let folder = scratch / name
  createDir(folder / "sub")
  writeFile(folder / "b.html", """<h1 id="x,y">b</h1><a name="z" href="#z">z</a>""")
  writeFile(folder / "sub" / "a.html", body)
  execCmdEx(quoteShell(tool) & " " & quoteShell(folder))

block resolving:
  let (output, code) = check(
    "good",
    """<h1 id="top">a</h1>
    <a href="#top">1</a> <a href="../b.html">2</a> <a href="../b.html?v=1">3</a>
    <a href="../b.html#x%2Cy">4</a> <a href="../b.html#z">5</a> <script src="a.html"></script>
    <a href="https://example.invalid/none.html">6</a> <a href="//example.invalid/n">7</a>
    <a href="mailto:nobody@example.invalid">8</a> <a href="javascript:void(0)">9</a>""",
  )
  doAssert code == 0, output

block dead:
  for i, link in [
    """<a href="none.html">""", """<a href="b.html">""",
    """<a href="../b.html#none">""", """<a href="#none">""",
    """<script src="none.js">""",
  ]:
    let (output, code) = check("dead" & $i, link)
    let target = link.split('"')[1]
    doAssert code == 1, link & ": " & output
    doAssert "sub" / "a.html: " & target in output, output

block noPage:
  createDir(scratch / "empty")
  let (output, code) = execCmdEx(quoteShell(tool) & " " & quoteShell(scratch / "empty"))
  doAssert code == 2, output

block noFolder:
  let (output, code) = execCmdEx(quoteShell(tool))
  doAssert code == 2, output

removeDir(scratch)
