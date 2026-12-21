#!/usr/bin/env python3
"""Tests of results.py and ``nim acceptanceRead`` on workbooks written here: hand-made
sheet XML (inline and shared strings) and, when it imports, openpyxl (shared strings,
as Excel saves them).

    python3 -B test_results.py
"""

import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

if sys.version_info < (3, 10):
    sys.exit("test_results.py needs Python 3.10 or newer (sys.orig_argv)")
sys.dont_write_bytecode = True


def should_reexec(os_name, utf8_mode):
    """True when this process should restart in UTF-8 mode.

    Only POSIX, and only when UTF-8 mode is off. Windows passes arguments as UTF-16
    whatever the code page, and its os.execv joins arguments without quotes, so a path
    holding a space breaks. ``-X utf8`` is not an environment variable, so a child that
    sets PYTHONIOENCODING=cp1252 keeps that override.
    """
    return os_name == "posix" and not utf8_mode


def replay_args(orig_argv):
    """The arguments after the interpreter for a UTF-8 re-run, or None for no re-run.

    Only a script path or ``-m`` is replayed, with the interpreter's own options before it.
    Stdin (``-``), ``-c`` in any form (``-c``, ``-Bc``, ``-cCODE``), an interactive start
    and an embedding are not: a restart would discard the code the caller supplied.
    """
    args = list(orig_argv[1:])
    result = None
    i = 0
    while result is None and i < len(args):
        arg = args[i]
        if arg == "-" or not arg.startswith("-"):
            # stdin is not replayable; anything else is the script path.
            if arg != "-":
                result = args
            i = len(args)
        elif arg.startswith("--"):
            i += 2 if arg == "--check-hash-based-pycs" else 1
        else:
            # A cluster such as -Bc or -BXutf8: the first option that takes a value ends it.
            for j, flag in enumerate(arg[1:], 1):
                if flag in "cm":
                    # -c: code, not replayable. -m: replayable when it names a module.
                    if flag == "m" and (j + 1 < len(arg) or i + 1 < len(args)):
                        result = args
                    i = len(args)
                    break
                if flag in "WXQ":
                    i += 1 if j + 1 < len(arg) else 2
                    break
            else:
                i += 1
    return result


def skip_if_ascii_and_not_rerun(test):
    """Skip a test that passes a non-ASCII path when this process stayed in an ASCII
    locale (stdin or ``-c``: not replayed into UTF-8 mode)."""
    if os.name != "posix" or sys.flags.utf8_mode:
        return
    encoding = sys.getfilesystemencoding().lower()
    if encoding in ("ascii", "ansi_x3.4-1968", "us-ascii"):
        test.skipTest(
            "ASCII locale and this invocation cannot be re-run into UTF-8 mode")


# A test passes a non-ASCII path. UTF-8 mode lets that argument through.
# subprocess.call gives the re-run's exit code. sys.executable is one argument, so a
# path holding a space is not split.
if should_reexec(os.name, sys.flags.utf8_mode):
    command = replay_args(sys.orig_argv)
    if command is not None:
        sys.exit(subprocess.call([sys.executable, "-X", "utf8", "-B", *command]))
# The scripts print UTF-8. text=True alone decodes a pipe in the parent code page, so cp1252
# reads Jörg as JÃ¶rg. The subprocesses below pass encoding="utf-8"; this stand-in is that
# code page, so a missing encoding fails here the same way. It patches subprocess._text_encoding,
# which exists from Python 3.11; on older Pythons this is a no-op (test_stand_in_is_live skips).
if hasattr(subprocess, "_text_encoding"):
    subprocess._text_encoding = lambda: "cp1252"
HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
RESULTS = HERE / "results.py"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
HEADER = ["Row", "Result", "Detail"]


def column(n):
    letters = ""
    while n:
        n, r = divmod(n - 1, 26)
        letters = chr(65 + r) + letters
    return letters


def xml_book(path, sheets, shared=False):
    """A workbook of ``sheets`` as ``[(name, rows)]``; texts inline or in a shared table."""
    strings = []

    def cell(ref, value):
        if value is None:
            return ""
        if isinstance(value, float):
            return f'<c r="{ref}"><v>{value!r}</v></c>'
        if shared:
            strings.append(value)
            return f'<c r="{ref}" t="s"><v>{len(strings) - 1}</v></c>'
        return f'<c r="{ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'

    parts = {}
    rels = []
    for i, (name, rows) in enumerate(sheets, 1):
        data = "".join(f'<row r="{r}">' + "".join(cell(f"{column(c)}{r}", v)
                                                    for c, v in enumerate(row, 1)) + "</row>"
                       for r, row in enumerate(rows, 1))
        parts[f"xl/worksheets/sheet{i}.xml"] = \
            f'<worksheet xmlns="{MAIN}"><sheetData>{data}</sheetData></worksheet>'
        rels.append((f"{REL}/worksheet", f"worksheets/sheet{i}.xml"))
    if shared:
        parts["xl/sharedStrings.xml"] = (f'<sst xmlns="{MAIN}">' + "".join(
            f"<si><t>{escape(s)}</t></si>" for s in strings) + "</sst>")
        rels.append((f"{REL}/sharedStrings", "sharedStrings.xml"))
    sheet_list = "".join(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
                         for i, (name, _) in enumerate(sheets, 1))
    parts["xl/workbook.xml"] = (f'<workbook xmlns="{MAIN}" xmlns:r="{REL}">'
                                f"<sheets>{sheet_list}</sheets></workbook>")
    parts["xl/_rels/workbook.xml.rels"] = (f'<Relationships xmlns="{PKG}">' + "".join(
        f'<Relationship Id="rId{i}" Type="{t}" Target="{target}"/>'
        for i, (t, target) in enumerate(rels, 1)) + "</Relationships>")
    parts["_rels/.rels"] = (f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" '
                            f'Type="{REL}/officeDocument" Target="xl/workbook.xml"/>'
                            "</Relationships>")
    with zipfile.ZipFile(path, "w") as package:
        for name, text in parts.items():
            package.writestr(name, text)


def utf8_path(path):
    """``path`` as the scripts print it: filesystem bytes read as UTF-8, not the code page."""
    return os.fsencode(path).decode("utf-8")


def lf(text):
    """``text`` with each line ended by one LF, whatever ended it: LF, CRLF as on Windows, or
    a CR added again before a CRLF (left as CRLF by ``text=True``). No empty line is kept."""
    return "".join(line + "\n" for line in re.split(r"[\r\n]+", text) if line)


def results_rows(statuses):
    return [HEADER] + [[f"r-{i}", s, f"detail {i}"] for i, s in enumerate(statuses, 1)]


class ResultsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="results-"))

    def tearDown(self):
        shutil.rmtree(self.tmp)

    def run_results(self, sheets, *options, shared=True):
        path = self.tmp / "book.xlsm"
        xml_book(path, sheets, shared)
        return subprocess.run([sys.executable, "-B", str(RESULTS), str(path), *options],
                              capture_output=True, text=True, encoding="utf-8")

    def test_every_status(self):
        """Seen to fail with the passing guard returning True."""
        statuses = ["ok", "FAIL", "fact", "NOT RUN", "NO VERDICT", "about to run"]
        for shared in (True, False):
            run = self.run_results([("Results", results_rows(statuses)), ("Work", [])],
                                   shared=shared)
            self.assertEqual(run.returncode, 1, run.stdout + run.stderr)
            lines = run.stdout.splitlines()
            self.assertEqual(lines[-1], "ok 1, FAIL 1, fact 1, NOT RUN 1, NO VERDICT 1, "
                                        "about to run 1")
            self.assertEqual(lines[0], "sheets: Results")
            self.assertEqual(lines[1], "Row  Result        Detail")
            self.assertEqual(lines[7], "r-6  about to run  detail 6")
            self.assertEqual(lines[3], "r-2  FAIL          detail 2")

    def test_only_ok_and_fact_pass(self):
        run = self.run_results([("Results", results_rows(["ok", "fact", "ok"]))])
        self.assertEqual(run.returncode, 0, run.stdout + run.stderr)
        self.assertEqual(run.stdout.splitlines()[-1], "ok 2, FAIL 0, fact 1, NOT RUN 0, "
                                                      "NO VERDICT 0, about to run 0")
        for bad in ["FAIL", "NOT RUN", "NO VERDICT", "about to run", "Ok", None]:
            run = self.run_results([("Results", results_rows(["ok", bad]))])
            self.assertEqual(run.returncode, 1, f"{bad}: {run.stdout}")
        self.assertTrue(run.stdout.splitlines()[-1].endswith(", other 1"), run.stdout)

    def test_numbers_have_17_digits(self):
        rows = [HEADER, ["n-1", "FAIL", 0.1], [3.0, "ok", 1 / 3], ["n-3", "ok", -2.5e-17],
                ["n-4", "ok", 1e308]]
        run = self.run_results([("Results", rows)])
        lines = run.stdout.splitlines()
        self.assertEqual(lines[2], "n-1  FAIL    0.10000000000000001")
        self.assertEqual(lines[3], "3    ok      0.33333333333333331")
        self.assertEqual(lines[4], "n-3  ok      -2.4999999999999999e-17")
        # The double nearest 1e308 has zeros in digits 2 to 17.
        self.assertEqual(lines[5], "n-4  ok      1e+308")

    def test_text_escapes(self):
        run = self.run_results([("Results", [HEADER, ["t-1", "FAIL", "a\tb\\c"]])])
        self.assertEqual(run.stdout.splitlines()[2], "t-1  FAIL    a\\tb\\\\c")

    def test_empty_results(self):
        """An empty first sheet has no Row, Result, Detail header."""
        run = self.run_results([("Results", []), ("Work", [])])
        self.assertEqual(run.returncode, 1, run.stdout + run.stderr)
        self.assertIn("sheet 'Results': A1:C1 holds '', '', ''", run.stderr)
        self.assertEqual(run.stdout, "")

    def test_header_only(self):
        """Seen to fail with ``bool(statuses) and`` left out of the passing guard."""
        run = self.run_results([("Results", [HEADER])])
        self.assertEqual(run.returncode, 1, run.stdout)
        self.assertEqual(run.stdout.splitlines()[-1], "ok 0, FAIL 0, fact 0, NOT RUN 0, "
                                                      "NO VERDICT 0, about to run 0")

    def test_wrong_header(self):
        run = self.run_results([("Results", [["Name", "Value"], ["ok", "ok"]])])
        self.assertEqual(run.returncode, 1, run.stdout + run.stderr)
        self.assertIn("sheet 'Results': A1:C1 holds 'Name', 'Value', ''", run.stderr)
        self.assertEqual(run.stdout, "")

    def test_no_results_sheet(self):
        """A first sheet that is not the table is an error naming that sheet."""
        run = self.run_results([("Sheet1", [["x"]]), ("Sheet2", [])])
        self.assertEqual(run.returncode, 1)
        self.assertIn("sheet 'Sheet1': A1:C1 holds 'x', '', ''", run.stderr)
        self.assertEqual(run.stdout, "")

    def test_first_sheet_by_position(self):
        """The table is the first sheet whatever its name, and --work reads the second.
        The first line names the sheets read. Seen to fail when the reader required a
        sheet named Results: stderr was ``no sheet 'Results'; the sheets are Sheet1,
        Sheet2`` and stdout was empty."""
        sheets = [("Sheet1", results_rows(["ok", "fact"])),
                  ("Sheet2", [["w", 1.25]])]
        run = self.run_results(sheets, "--work")
        self.assertEqual(run.returncode, 0, run.stdout + run.stderr)
        self.assertEqual(run.stdout.splitlines()[0], "sheets: Sheet1, Sheet2")
        self.assertIn("r-1  ok ", run.stdout)
        self.assertIn("Work sheet:\n", run.stdout)
        self.assertIn("1.25", run.stdout)
        plain = self.run_results(sheets)
        self.assertEqual(plain.returncode, 0, plain.stdout + plain.stderr)
        self.assertEqual(plain.stdout.splitlines()[0], "sheets: Sheet1")
        self.assertNotIn("Work sheet:", plain.stdout)

    def test_results_sheet_not_first(self):
        """A first sheet whose A1:C1 is not Row, Result, Detail is an error naming that
        sheet and what A1:C1 holds, even when a later sheet is named Results.
        Seen to fail when the reader took the sheet named Results and exited 0."""
        run = self.run_results([
            ("Cover", [["Title", "Date", "Note"], ["x", "y", "z"]]),
            ("Results", results_rows(["ok"])),
        ])
        self.assertEqual(run.returncode, 1, run.stdout + run.stderr)
        self.assertIn("sheet 'Cover'", run.stderr)
        self.assertIn("A1:C1 holds 'Title', 'Date', 'Note'", run.stderr)
        self.assertNotIn("r-1", run.stdout)

    def test_not_a_workbook(self):
        path = self.tmp / "plain.xlsm"
        path.write_text("not a zip")
        run = subprocess.run([sys.executable, "-B", str(RESULTS), str(path)],
                             capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(run.returncode, 1)
        self.assertIn("results.py:", run.stderr)

    def test_usage(self):
        run = subprocess.run([sys.executable, "-B", str(RESULTS)], capture_output=True,
                             text=True, encoding="utf-8")
        self.assertEqual(run.returncode, 2)
        self.assertIn("BOOK [--work]", run.stderr)

    def test_work_on_request(self):
        sheets = [("Results", results_rows(["ok"])),
                  ("Work", [["W1", None, 0.25], [None, "longer text", None]])]
        plain = self.run_results(sheets)
        self.assertNotIn("Work sheet:", plain.stdout)
        run = self.run_results(sheets, "--work")
        self.assertEqual(run.returncode, 0, run.stdout + run.stderr)
        tail = run.stdout.split("Work sheet:\n")[1].splitlines()
        self.assertEqual(tail, ["W1               0.25", "    longer text"])
        empty = self.run_results([("Results", results_rows(["ok"])), ("Work", [])], "--work")
        self.assertIn("Work sheet:\n(empty)\n", empty.stdout)

    def test_openpyxl_workbook(self):
        """A workbook written by openpyxl. openpyxl 3.1 stores text inline, not in the
        shared-string table Excel writes; test_every_status covers that table."""
        try:
            import openpyxl
        except ImportError as error:
            self.skipTest(f"openpyxl does not import ({error}): the shared-strings form "
                          "Excel writes is covered only by the hand-made XML")
        book = openpyxl.Workbook()
        results = book.active
        results.title = "Results"
        for row in results_rows(["ok", "fact", "FAIL"]) + [["n-1", "ok", 0.1]]:
            results.append(row)
        book.create_sheet("Work").append(["w", 1.5])
        path = self.tmp / "openpyxl.xlsx"
        book.save(path)
        run = subprocess.run([sys.executable, "-B", str(RESULTS), str(path), "--work"],
                             capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(run.returncode, 1, run.stdout + run.stderr)
        lines = run.stdout.splitlines()
        self.assertEqual(lines[0], "sheets: Results, Work")
        self.assertEqual(lines[4], "r-3  FAIL    detail 3")
        self.assertEqual(lines[5], "n-1  ok      0.10000000000000001")
        self.assertEqual(lines[6], "ok 2, FAIL 1, fact 1, NOT RUN 0, NO VERDICT 0, "
                                   "about to run 0")
        self.assertEqual(lines[-1], "w  1.5")

    def test_nim_task(self):
        """``nim acceptanceRead`` run from the project folder on a workbook in that folder,
        by a relative and an absolute path. ``--skipParentCfg:on`` skips an enclosing
        checkout's config.nims; nim then takes the workbook as the project file, so the
        workbook has to sit in the project folder or the task is not found. Seen to fail
        with the workbook in a subfolder (`arguments can only be given if the '--run'
        option is selected`). Seen to fail
        with the task passing a relative path on unchanged (its command runs in
        config.nims's folder, not the caller's) and with Python's -X utf8 omitted
        (J??rg in the diagnostic under an ASCII locale)."""
        skip_if_ascii_and_not_rerun(self)
        nim = os.environ.get("NIMVBA_NIM", "nim")
        env = dict(os.environ, LC_ALL="C", PYTHONUTF8="0", PYTHONCOERCECLOCALE="0")
        (ROOT / "dist").mkdir(exist_ok=True)

        def placed(prefix):
            fd, name = tempfile.mkstemp(prefix=prefix, suffix=".xlsm", dir=ROOT)
            os.close(fd)
            path = Path(name)
            self.addCleanup(path.unlink, missing_ok=True)
            return path

        good = placed("J\u00f6rg-good-")
        bad = placed("J\u00f6rg-bad-")
        xml_book(good, [("Results", results_rows(["ok", "fact"])), ("Work", [["w"]])], True)
        xml_book(bad, [("Results", results_rows(["ok", "NOT RUN"]))], True)
        for path, code in [(good, 0), (bad, 1)]:
            run = subprocess.run([nim, "--skipParentCfg:on", "--hints:off", "acceptanceRead",
                                  os.path.relpath(path, ROOT / "dist"), "--work"],
                                 cwd=ROOT / "dist", capture_output=True, text=True,
                                 encoding="utf-8", env=env)
            self.assertEqual(run.returncode, code, run.stdout + run.stderr)
            self.assertTrue(run.stdout.startswith("sheets: Results"), run.stdout)
            self.assertIn("\nr-1  ok ", run.stdout)
        # bad.xlsm has no second sheet: the table comes first, then the error. The lines are
        # compared, not what ends them (CRLF on Windows). The path is UTF-8, as the script
        # prints it.
        self.assertTrue(lf(run.stdout).endswith(
            "about to run 0\nresults.py: " + utf8_path(bad) +
            ": no second sheet; the sheets are Results\n"), repr(run.stdout))
        self.assertIn("Work sheet:\nw\n", lf(subprocess.run(
            [nim, "--skipParentCfg:on", "--hints:off", "acceptanceRead", str(good), "--work"],
            cwd=ROOT,
            capture_output=True, text=True, encoding="utf-8", env=env).stdout))
        absolute = subprocess.run([nim, "--skipParentCfg:on", "--hints:off", "acceptanceRead",
                                   str(bad), "--work"],
                                  cwd=ROOT, capture_output=True, text=True,
                                  encoding="utf-8", env=env)
        self.assertEqual(absolute.returncode, 1, absolute.stdout + absolute.stderr)
        self.assertEqual(lf(absolute.stdout), lf(run.stdout))

    def test_utf8_on_any_code_page(self):
        """Each script of the kit prints UTF-8 when the console's code page is cp1252, as on
        Windows (PYTHONIOENCODING=cp1252 stands in for it): results.py and readbook.py a cell
        holding U+1F600, zipkit.py and xlsm.py an error naming a folder that holds it. Seen to
        fail with the reconfigure removed from each script alone: UnicodeEncodeError on stdout,
        or on stderr cp1252 bytes and the character written as \\U0001f600. Seen to fail with
        the parent left in an ASCII locale: UnicodeEncodeError passing the folder, before the
        script ran. The child keeps PYTHONIOENCODING=cp1252. When this process cannot be
        re-run (stdin or -c) and the locale is ASCII, the test skips instead."""
        skip_if_ascii_and_not_rerun(self)
        if os.name == "posix" and os.environ.get("NIMVBA_ASCII_PARENT") != "1":
            env = os.environ.copy()
            env["LC_ALL"] = "C"
            env["PYTHONUTF8"] = "0"
            env["PYTHONCOERCECLOCALE"] = "0"
            env["NIMVBA_ASCII_PARENT"] = "1"
            parent = subprocess.run(
                [sys.executable, "-B", str(HERE / "test_results.py"),
                 "ResultsTest.test_utf8_on_any_code_page"],
                capture_output=True, text=True, encoding="utf-8", env=env)
            self.assertEqual(parent.returncode, 0, parent.stdout + parent.stderr)
        env = {k: v for k, v in os.environ.items() if k not in ("PYTHONIOENCODING", "PYTHONUTF8")}
        env["PYTHONIOENCODING"] = "cp1252"
        cell = "hello, J\u00f6rg \U0001f600"
        path = self.tmp / "book.xlsm"
        xml_book(path, [("Results", results_rows(["ok"]) + [["r-2", "ok", cell]])])
        missing = self.tmp / cell
        for script, args, stream in [
                (RESULTS, [path], "stdout"),
                (HERE / "book" / "readbook.py", [path], "stdout"),
                (HERE / "zipkit.py", ["--check", missing, missing, "c"], "stderr"),
                (HERE / "book" / "xlsm.py", [missing / "o.xlsm", "a", "b", missing / "M.bas"],
                 "stderr")]:
            run = subprocess.run([sys.executable, "-B", str(script), *map(str, args)],
                                 capture_output=True, text=True, encoding="utf-8", env=env)
            self.assertIn(cell, getattr(run, stream),
                          f"{script.name}: {run.stdout!r} {run.stderr!r}")

    def test_line_ends(self):
        """lf() reads output with Windows line ends as the same lines with LF. Seen to fail
        with lf() splitting on LF alone: each line kept its CR."""
        for end in ("\n", "\r\n", "\r\r\n"):
            text = end.join(["ok 1, about to run 0", "results.py: x.xlsm: no second sheet", ""])
            self.assertEqual(lf(text), "ok 1, about to run 0\nresults.py: x.xlsm: no second "
                                       "sheet\n", repr(text))


class ReexecTest(unittest.TestCase):
    """The UTF-8 re-run (at import) keeps the caller's command line, exit code and interpreter.
    On POSIX only: Windows skips it (should_reexec). A child starts under an ASCII locale with
    UTF-8 mode off, so the re-run happens, unless the invocation is not a script path or -m.
    Saw fail first: with the re-run passing only sys.argv, test_module_form failed (the child
    ran `python3 -m unittest` as a file: exit 2). The exit code, the space in the interpreter
    path and the cp1252 stand-in passed before that fix as well, since Linux's os.execv never
    split arguments; they are checked one guard at a time below."""

    ASCII = {**os.environ, "LC_ALL": "C", "PYTHONUTF8": "0", "PYTHONCOERCECLOCALE": "0",
             "PYTHONDONTWRITEBYTECODE": "1"}

    def test_module_form(self):
        """`python -m unittest` re-runs in the same module form, and its tests pass."""
        run = subprocess.run([sys.executable, "-B", "-m", "unittest",
                              "test_results.ResultsTest.test_line_ends"],
                             cwd=HERE, capture_output=True, encoding="utf-8", env=self.ASCII)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn("\nOK", run.stderr)

    def test_exit_code(self):
        """A failing selection gives this run's exit code 1, and the re-run's tests run once."""
        run = subprocess.run([sys.executable, str(HERE / "test_results.py"),
                              "ResultsTest.nosuch"],
                             capture_output=True, encoding="utf-8", env=self.ASCII)
        self.assertEqual(run.returncode, 1, run.stderr)
        self.assertEqual(run.stderr.count("Ran "), 1, run.stderr)

    def test_interpreter_path_with_a_space(self):
        """The re-run starts an interpreter whose path holds a space (Windows' Program Files)."""
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp) / "py dir"
            folder.mkdir()
            link = folder / Path(sys.executable).name
            try:
                os.symlink(sys.executable, link)
            except OSError as error:
                self.skipTest(f"no symlinks here: {error}")
            run = subprocess.run([str(link), str(HERE / "test_results.py"),
                                  "ResultsTest.test_line_ends"],
                                 capture_output=True, encoding="utf-8", env=self.ASCII)
            self.assertEqual(run.returncode, 0, run.stderr)

    def test_stand_in_is_live(self):
        """subprocess._text_encoding (Python 3.11 and later) gives cp1252 in this file."""
        if sys.version_info < (3, 11):
            self.skipTest("subprocess._text_encoding is from Python 3.11")
        self.assertTrue(hasattr(subprocess, "_text_encoding"))
        self.assertEqual(subprocess._text_encoding(), "cp1252")

    def _starts(self, args, **kwargs):
        """Run ``python args`` under an ASCII locale; return (result, UTF-8 modes at start).
        A sitecustomize in a scratch folder appends sys.flags.utf8_mode to a file at each
        interpreter start, so the file shows how many times the program was started."""
        with tempfile.TemporaryDirectory() as tmp:
            Path(tmp, "sitecustomize.py").write_text(
                "import os, sys\n"
                "with open(os.environ['NIMVBA_STARTS'], 'a') as f:\n"
                "    f.write(str(sys.flags.utf8_mode) + '\\n')\n")
            log = Path(tmp) / "starts.txt"
            env = dict(self.ASCII, NIMVBA_STARTS=str(log))
            env["PYTHONPATH"] = tmp + os.pathsep + env.get("PYTHONPATH", "")
            run = subprocess.run([sys.executable, *args], cwd=HERE, capture_output=True,
                                 encoding="utf-8", env=env, **kwargs)
            modes = log.read_text().split() if log.exists() else []
        return run, modes

    @unittest.skipUnless(os.name == "posix", "the re-run is POSIX only")
    def test_rerun_happens_once(self):
        """A script path is started twice: UTF-8 mode 0, then 1, and never a third time.
        Seen to fail with the re-run removed: modes ['0'] only."""
        run, modes = self._starts(["-B", str(HERE / "test_results.py"),
                                   "ResultsTest.test_line_ends"])
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertEqual(modes, ["0", "1"], run.stderr)

    @unittest.skipUnless(os.name == "posix", "stdin and -c are checked on POSIX only")
    def test_stdin_and_c_are_not_rerun(self):
        """Code fed on stdin or given with -c, also in a cluster (-Bc), is not restarted:
        one start, and the code after the import runs (exit 9). Seen to fail with the
        -c check removed from the cluster loop: python3 -Bc started twice and exited 0."""
        code = "import test_results\nraise SystemExit(9)\n"
        for args, kwargs in [(["-B", "-"], {"input": code}), (["-B", "-c", code], {}),
                             (["-Bc", code], {}), (["-c" + code], {})]:
            run, modes = self._starts(args, **kwargs)
            self.assertEqual((run.returncode, modes), (9, ["0"]), f"{args[:2]}: {run.stderr}")

    @unittest.skipUnless(os.name == "posix", "stdin is checked on POSIX only")
    def test_utf8_skips_when_stdin_stays_ascii(self):
        """Fed on stdin under an ASCII locale, the test that passes a non-ASCII path skips
        with a reason instead of UnicodeEncodeError. Seen to fail with the skip removed."""
        script = (HERE / "test_results.py").read_text(encoding="utf-8")
        run = subprocess.run(
            [sys.executable, "-B", "-", "ResultsTest.test_utf8_on_any_code_page"],
            input=script, cwd=HERE, capture_output=True, encoding="utf-8", env=self.ASCII)
        text = run.stdout + run.stderr
        self.assertEqual(run.returncode, 0, text)
        self.assertIn("cannot be re-run into UTF-8 mode", text)

    def test_windows_skips_reexec(self):
        """The re-run decision takes os.name and the UTF-8 flag. Windows (nt) never re-runs,
        even with UTF-8 mode off; POSIX re-runs only then. Seen to fail with the POSIX check
        removed: should_reexec('nt', False) was True. Seen to fail with the UTF-8 check
        removed: should_reexec('posix', True) was True."""
        self.assertFalse(should_reexec("nt", False), "nt with UTF-8 off must not re-run")
        self.assertFalse(should_reexec("nt", True), "nt with UTF-8 on must not re-run")
        self.assertTrue(should_reexec("posix", False), "posix with UTF-8 off must re-run")
        self.assertFalse(should_reexec("posix", True), "posix with UTF-8 on must not re-run")

    def test_replay_script_or_module_only(self):
        """A script path and -m are replayed with the interpreter's options kept; stdin, -c in
        any form and an embedding are not. Seen to fail with the -c check removed: ['-Bc',
        'code'] was replayed; with the -m branch removed: ['-m', 'unittest'] gave None."""
        py = "/usr/bin/python3"
        for argv, want in [
                ([py, "-B", "/tmp/t.py", "T"], ["-B", "/tmp/t.py", "T"]),
                ([py, "-X", "dev", "-W", "error", "/t.py"], ["-X", "dev", "-W", "error", "/t.py"]),
                ([py, "-Xdev", "-m", "unittest", "T"], ["-Xdev", "-m", "unittest", "T"]),
                ([py, "-Bm", "unittest"], ["-Bm", "unittest"]),
                ([py, "-m"], None), ([py], None), ([], None), ([py, "-"], None),
                ([py, "-B", "-"], None), ([py, "-c", "code"], None),
                ([py, "-Bc", "code"], None), ([py, "-cprint(1)"], None),
                ([py, "-W", "error", "-c", "x"], None)]:
            self.assertEqual(replay_args(argv), want, argv)


if __name__ == "__main__":
    unittest.main(verbosity=2)
