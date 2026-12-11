## Guard: each native Windows build command says it is derived from the Linux
## cross-build and has not been run on Windows itself.
## Saw fail first: with the sentence removed after the Quick Start command,
## "README.md: no derivation sentence after `nim c --app:lib -d:release -o:MyTool.dll mytool.nim`".

import std/[assertions, os, strutils]

const sentence =
  "This command is derived from the Linux cross-build, which is what the tests run; " &
  "it has not yet been run on Windows itself."

const myLib = "nim c --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim"
const myTool = "nim c --app:lib -d:release -o:MyTool.dll mytool.nim"

func plain(text: string): string =
  var gap = false
  for line in text.splitLines:
    var s = line
    if s.startsWith("##"):
      s = s[2 .. ^1]
    s = s.strip
    if s.len == 0:
      if result.len > 0 and not gap:
        result.add ' '
        gap = true
    else:
      if result.len > 0 and not gap:
        result.add ' '
      result.add s
      gap = false

proc follows(file, command, text: string) =
  var start = 0
  var found = 0
  while true:
    let i = text.find(command, start)
    if i < 0:
      break
    found.inc
    let endAt = min(text.len, i + command.len + 220)
    let window = text[i + command.len ..< endAt]
    doAssert sentence in window,
      file & ": no derivation sentence after `" & command & "`"
    start = i + command.len
  doAssert found > 0, file & ": command not found: " & command

let root = currentSourcePath().parentDir.parentDir
let readme = plain(readFile(root / "README.md"))

block quick_start:
  follows("README.md", myTool, readme)

block example_compile_and_development:
  follows("README.md", myLib, readme)
  follows("README.md", "nimble example_mylib", readme)

block example_readme:
  let text = plain(readFile(root / "examples" / "mylib" / "README.md"))
  follows("examples/mylib/README.md", myLib, text)

block module_doc:
  let text = plain(readFile(root / "src" / "nimvba.nim"))
  follows("src/nimvba.nim", myLib, text)
