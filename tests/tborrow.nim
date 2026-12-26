## Copying, moving or returning a `withBorrow` view is a compile error.
## `addr`, `swap`, a `{.cursor.}` variable and a closure are not prevented and
## leave a dangling view.
## The array is unlocked in every case. The view is undeclared after its
## statement. Each fixture is compiled for 64-bit Windows to C only, so no C
## compiler or Wine is needed. Fails when one of these ways out compiles or is
## refused with another message, when `view` after its block compiles, or when
## `withBorrow` binds the view as a plain local (then `return view` compiles).
## It checks the ways out, not each hook apart: with only `=copy` allowed, Nim
## 2.4.4 still refuses every fixture.
## Nim 2.4.2 words the refusal of a copy as `=copy`, Nim 2.4.4 as `=dup`: a
## fixture with two words in its list accepts either one, and no other text.
## Breakage checked: a working `=copy` and `=dup` on Borrow (the `return`
## fixture then compiles, and `copy` is refused for `=sink` instead); accepting
## only the first word of a list (the `copy` fixture then fails with the 2.4.4
## `=dup` message).

import std/[assertions, os, osproc, strutils]

const header = """
import winim/inc/objbase
import nimvba/marshal
"""

const allowed = """
proc total(src: ptr VARIANT): float64 =
  withBorrow(src, view):
    if view.read[:float64]() < 0:
      return 0.0
    withBorrow(src, again):
      result = numberAt(view, 0, 0) + numberAt(again, 0, 0)
discard total(nil)
"""

const twoViews = """
proc both(src: ptr VARIANT): float64 =
  withBorrow(src, view):
    result = numberAt(view, 0, 0)
  withBorrow(src, view):
    result += numberAt(view, 0, 0)
discard both(nil)
"""

# The one copy the compiler lets through: a `{.cursor.}` variable. The docs
# say so, so this must compile.
const cursorCopy = """
var kept {.cursor.}: Borrow
proc keep(src: ptr VARIANT) =
  withBorrow(src, view):
    kept = view
keep(nil)
"""

const escapes = [
  (
    "copy",
    """
var kept: Borrow
proc keep(src: ptr VARIANT) =
  withBorrow(src, view):
    kept = view
keep(nil)
""",
    @[
      "'=copy' is not available for type <Borrow>",
      "'=dup' is not available for type <Borrow>",
    ],
  ),
  (
    "return",
    """
proc leak(src: ptr VARIANT): Borrow =
  withBorrow(src, view):
    return view
discard leak(nil)
""",
    @[
      "'=copy' is not available for type <Borrow>",
      "'=dup' is not available for type <Borrow>",
    ],
  ),
  (
    "add",
    """
var kept: seq[Borrow]
proc keep(src: ptr VARIANT) =
  withBorrow(src, view):
    kept.add view
keep(nil)
""",
    @["'=dup' is not available for type <Borrow>"],
  ),
  (
    "move",
    """
var kept: Borrow
proc keep(src: ptr VARIANT) =
  withBorrow(src, view):
    kept = move view
keep(nil)
""",
    @["'=sink' is not available for type <Borrow>"],
  ),
  (
    "ensureMove",
    """
proc leak(src: ptr VARIANT): Borrow =
  withBorrow(src, view):
    result = ensureMove(view)
discard leak(nil)
""",
    @["cannot move"],
  ),
  (
    "after",
    """
proc after(src: ptr VARIANT) =
  withBorrow(src, view):
    discard numberAt(view, 0, 0)
  discard numberAt(view, 0, 0)
after(nil)
""",
    @["undeclared identifier: 'view'"],
  ),
]

proc compileFixture(dir, name, body: string): tuple[output: string, exitCode: int] =
  let root = currentSourcePath().parentDir.parentDir
  let src = dir / name & ".nim"
  writeFile(src, header & body)
  result = execCmdEx(
    quoteShell(getCurrentCompilerExe()) &
      " c --compileOnly --hints:off --warnings:off --os:windows --cpu:amd64 --mm:orc" &
      " --path:" & quoteShell(root / "src") & " --path:" &
      quoteShell(root / "deps" / "winim") & " --nimcache:" &
      quoteShell(dir / name & "-cache") & " " & quoteShell(src)
  )

proc main() =
  let dir = getTempDir() / "nimvba tborrow-" & $getCurrentProcessId()
  removeDir(dir)
  createDir(dir)
  try:
    let ok = compileFixture(dir, "allowed", allowed)
    doAssert ok.exitCode == 0, ok.output
    let named = compileFixture(dir, "twoViews", twoViews)
    doAssert named.exitCode == 0, named.output
    let cursor = compileFixture(dir, "cursorCopy", cursorCopy)
    doAssert cursor.exitCode == 0,
      "a {.cursor.} copy of the view is an error: " & cursor.output
    for (name, body, expected) in escapes:
      let bad = compileFixture(dir, name, body)
      doAssert bad.exitCode != 0, name & " compiled: a view left its block"
      var worded = false
      for want in expected:
        if want in bad.output:
          worded = true
      doAssert worded, name & ": " & bad.output
  finally:
    removeDir(dir)

main()
