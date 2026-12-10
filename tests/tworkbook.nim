## The workbook writer and reader in examples/acceptance/book (Python 3, standard library
## only): runs its unittest file, `test_book.py`, and expects every test in it to pass.
## The Python tests cover the compression against the specification's worked examples,
## the compound file's sectors, chains, directory entries and red-black tree, the `dir`
## records in order, the PROJECT and PROJECTwm streams, round trips of modules of 0 and
## 5,000 lines and a 31-character name, padding of a short incompressible module, a
## module named like a project stream, the refusals, the package's parts and fixed
## bytes, and the reader on hand-made sheet XML
## with every cell kind.
## Saw fail first: writing the copy-token offset without its `- 1` fails
## `test_examples_compress`, and this file reports the unittest output; a test file that
## runs fewer tests than `expectedTests` (one test renamed so it is not collected) fails
## the count. Each Python test names in its docstring the change it was seen to fail on.

import std/[assertions, os, osproc, strutils]

const expectedTests = 35

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  let python = when defined(windows): "python" else: "python3"
  let script = root / "examples" / "acceptance" / "book" / "test_book.py"
  # -B: no __pycache__ beside the scripts.
  let (output, code) = execCmdEx(quoteShellCommand([python, "-B", script]))
  doAssert code == 0, "test_book.py failed:\n" & output
  doAssert ("Ran " & $expectedTests & " tests") in output,
    "test_book.py did not run " & $expectedTests & " tests:\n" & output
  doAssert "\nOK" in output, output

when isMainModule:
  main()
