## The check of the Excel acceptance kit (`examples/acceptance/zipkit.py`, Python 3): runs its
## unittest file, `test_zipkit.py`, on a small kit of fake DLLs (a PE header only) and short
## modules, and expects every test to pass. The kit as built passes and two runs give the same
## zip; each planted defect fails with its own message: an extra file, a missing DLL, one
## changed byte in a workbook module, an x64 `Bits.dll`, a file that is not a DLL, a module
## that is not the one built, a wrong digest or commit in KIT.txt, other sheet names, a README
## with LF line ends, a time table copied by hand instead of generated from the risky rows, a
## README that names AlsoMissing.bas, a handled file the README does not name, a padded
## module checked without its padding, a risky row wrapped off its budget line, and a README
## with a line added after the build. A changed Acceptance.xlsm is refused and left as it was;
## an untouched build, a folder without KIT.txt, and a KIT.txt that does not list the workbook
## are replaced. `nim acceptanceKit` refuses that changed workbook before it writes.
## Saw fail first: with each `# guard:` of zipkit.py removed alone (file-list, as-built,
## machine, sheets, module-bytes, kit-digest, readme-crlf, limits, limits-count, readme-names,
## readme-handled, readme-render, returned, returned-stop, returned-flag) and with the
## padding left out of the expected module text, its planted defect passed and its
## Python test failed.
## On POSIX the file runs a second time with Python's default file encoding ASCII, not UTF-8,
## as cp1252 is on Windows: a file written without `encoding="utf-8"` fails there. Saw fail
## first: with `test_readme_limits_follow_rows` writing rows.nim without it, UnicodeEncodeError.

import std/[assertions, os, osproc, strtabs, strutils]

const expectedTests = 24

proc passes(output: string; code: int; how: string) =
  doAssert code == 0, "test_zipkit.py failed" & how & ":\n" & output
  doAssert ("Ran " & $expectedTests & " tests") in output,
    "test_zipkit.py did not run " & $expectedTests & " tests" & how & ":\n" & output
  doAssert "\nOK" in output, output

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  let python = when defined(windows): "python" else: "python3"
  let script = root / "examples" / "acceptance" / "test_zipkit.py"
  # -B: no __pycache__ beside the scripts.
  let command = quoteShellCommand([python, "-B", script])
  let (output, code) = execCmdEx(command)
  passes(output, code, "")
  when defined(posix):
    # The C locale without UTF-8 mode or locale coercion: Python's default encoding is ASCII.
    let env = newStringTable(modeCaseSensitive)
    for key, value in envPairs():
      env[key] = value
    env["LC_ALL"] = "C"
    env["PYTHONUTF8"] = "0"
    env["PYTHONCOERCECLOCALE"] = "0"
    let (ascii, asciiCode) = execCmdEx(command, env = env)
    passes(ascii, asciiCode, " with an ASCII locale")

when isMainModule:
  main()
