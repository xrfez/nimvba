## The reader of a returned acceptance workbook (`examples/acceptance/results.py` and
## `nim acceptanceRead`): runs its unittest file, `test_results.py`, and expects every test to
## pass. The tests cover every result (`ok`, `FAIL`, `fact`, `NOT RUN`, `NO VERDICT`,
## `about to run`, unknown and empty), the aligned table and the summary line, numbers with 17
## significant digits, a first sheet read by position (Sheet1/Sheet2, and an error when another
## sheet is first), a wrong header naming the sheet and A1:C1, `--work` on the second sheet, a
## workbook written by openpyxl (skipped with its reason when openpyxl does not import), and
## `nim acceptanceRead` itself on workbooks inside the project folder, and the UTF-8 re-run of
## `test_results.py` with the caller's command line, exit code and interpreter path
## (`ReexecTest`: POSIX only, a `-m` rebuild without `orig_argv`, no re-run of stdin).
## Saw fail first: with every result passing, `test_every_status` failed; with an empty body
## passing, `test_header_only` failed; with the task passing a relative path on unchanged,
## `test_nim_task` failed; with the reader requiring a sheet named Results,
## `test_first_sheet_by_position` failed.
## `nim acceptanceRead`'s output is compared by its lines, not what ends them (CRLF on
## Windows). Saw fail first: with the comparison back at `run.stdout.endswith(...)` and the
## task's lines ended by CR CR LF (a wrapper named by NIMVBA_NIM), `test_nim_task` failed; with
## `lf()` splitting on LF alone, `test_line_ends` failed.
## results.py, readbook.py, zipkit.py and xlsm.py print UTF-8 whatever the console's code page
## (`test_utf8_on_any_code_page`, with PYTHONIOENCODING=cp1252). The tests read that output as
## UTF-8, and on POSIX the interpreter is in UTF-8 mode before a non-ASCII path is passed
## (an invocation that cannot be re-run skips that test under an ASCII locale); the child
## keeps PYTHONIOENCODING=cp1252. Saw fail first: with the reconfigure removed from each
## script alone, that test failed for that script; with the pipe left to cp1252, a path
## holding Jörg compared as JÃ¶rg; with the UTF-8 re-exec removed under an ASCII locale,
## UnicodeEncodeError passing the folder.

import std/[assertions, os, osproc, strtabs, strutils]

const expectedTests = 26

proc main() =
  let root = currentSourcePath().parentDir.parentDir
  let python = when defined(windows): "python" else: "python3"
  let script = root / "examples" / "acceptance" / "test_results.py"
  let env = newStringTable(modeCaseSensitive)
  for key, value in envPairs():
    env[key] = value
  # The tests run `nim acceptanceRead` with the compiler that runs this file.
  env["NIMVBA_NIM"] = getCurrentCompilerExe()
  # -B: no __pycache__ beside the scripts.
  let (output, code) = execCmdEx(quoteShellCommand([python, "-B", script]), env = env)
  doAssert code == 0, "test_results.py failed:\n" & output
  doAssert ("Ran " & $expectedTests & " tests") in output,
    "test_results.py did not run " & $expectedTests & " tests:\n" & output
  doAssert "\nOK" in output, output
  for line in output.splitLines:
    if "skipped" in line:
      echo line

when isMainModule:
  main()
