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
## On POSIX the first run sets `PYTHONUTF8=1` for itself and its children, and TMPDIR to the
## `Jörg` folder the ASCII rerun uses. The runner's own TMPDIR is ASCII, so that folder is
## what makes the setting keep the refusal checks from seeing J??rg. Saw fail first: without
## that setting, under LC_ALL=C, PYTHONUTF8=0 and PYTHONCOERCECLOCALE=0,
## `test_changed_workbook_is_kept`, `test_keep_returned_writes_nothing` and
## `test_nim_acceptance_kit_refuses_before_build` failed with J??rg.
## On POSIX `KitTest.test_readme_limits_follow_rows` runs again with Python's default file
## encoding ASCII, not UTF-8, and that one test is the whole rerun. A file written without
## `encoding="utf-8"` fails there. The other tests are not rerun: a temporary path holding
## Jörg becomes J??rg under that locale, and the workbook-refusal checks then fail.
## Saw fail first: with `test_readme_limits_follow_rows` writing rows.nim without
## `encoding="utf-8"`, UnicodeEncodeError; with the rerun covering every test and TMPDIR
## holding Jörg, the refusal checks failed with J??rg.

import std/[assertions, os, osproc, strtabs, strutils]

const expectedTests = 24

proc passes(output: string, code: int, how: string) =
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
  when defined(posix):
    # UTF-8 mode for this run and every child it starts. TMPDIR is the Jörg folder the
    # ASCII rerun uses: the runner's own TMPDIR is ASCII. The ASCII rerun stays ASCII.
    let jorg = getTempDir() / "nimvba-kit-Jörg"
    createDir(jorg)
    let utf8Env = newStringTable(modeCaseSensitive)
    for key, value in envPairs():
      utf8Env[key] = value
    utf8Env["PYTHONUTF8"] = "1"
    utf8Env["TMPDIR"] = jorg
    let (output, code) = execCmdEx(command, env = utf8Env)
    passes(output, code, "")
  else:
    let (output, code) = execCmdEx(command)
    passes(output, code, "")
  when defined(posix):
    # The C locale without UTF-8 mode or locale coercion: Python's default encoding is ASCII.
    # Only the locale test: the refusal checks compare a path, and Jörg in it becomes J??rg.
    let env = newStringTable(modeCaseSensitive)
    for key, value in envPairs():
      env[key] = value
    env["LC_ALL"] = "C"
    env["PYTHONUTF8"] = "0"
    env["PYTHONCOERCECLOCALE"] = "0"
    env["TMPDIR"] = jorg
    let asciiCommand = quoteShellCommand(
      [python, "-B", script, "KitTest.test_readme_limits_follow_rows"]
    )
    let (ascii, asciiCode) = execCmdEx(asciiCommand, env = env)
    doAssert asciiCode == 0, "test_zipkit.py failed with an ASCII locale:\n" & ascii
    doAssert "Ran 1 test in " in ascii,
      "test_zipkit.py did not run 1 test with an ASCII locale:\n" & ascii
    doAssert "\nOK" in ascii, ascii

when isMainModule:
  main()
