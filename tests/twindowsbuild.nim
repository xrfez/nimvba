## Guard: README.md says once, in its requirements list beside "macOS is untested", that
## nothing has been run on Windows itself yet, and no file says it per command.
## Saw fail first: with the statement removed, "README.md: the statement occurs 0 times";
## doubled, "occurs 2 times"; moved to the end of its list, "not beside"; and with the old
## sentence put back in each file in turn, "<file>: a per-command sentence".

import std/[assertions, os, strutils]

const
  statement = "Nothing here has been run on Windows itself yet: every command this README " &
    "gives for building on Windows is derived from the Linux cross-build, which is what the " &
    "tests run."
  perCommand = "This command is derived from the Linux cross-build"

proc words(file: string): string =
  ## The file as one line: doc comment markers dropped, every run of whitespace one space.
  let root = currentSourcePath().parentDir.parentDir
  readFile(root / file).replace("##", " ").splitWhitespace.join(" ")

let readme = words("README.md")
doAssert readme.count(statement) == 1,
  "README.md: the statement occurs " & $readme.count(statement) & " times, not once"
doAssert "macOS is untested. " & statement in readme,
  "README.md: the statement is not beside \"macOS is untested.\""
for file in ["README.md", "examples/mylib/README.md", "src/nimvba.nim"]:
  doAssert perCommand notin words(file), file & ": a per-command sentence"
