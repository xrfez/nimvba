#!/usr/bin/env python3
"""Tests of zipkit.py on a small kit: fake DLLs that are only a PE header, and
short modules. Each planted defect must fail the check with its own message.

    python3 -B test_zipkit.py
"""

import os
import random
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import zipkit  # noqa: E402

# The scripts print UTF-8. text=True alone decodes a pipe in the parent code page, so cp1252
# reads Jörg as JÃ¶rg. The subprocesses below pass encoding="utf-8"; this stand-in is that
# code page, so a missing encoding fails here the same way.
if hasattr(subprocess, "_text_encoding"):
    subprocess._text_encoding = lambda: "cp1252"


def utf8_path(path):
    """``path`` as the scripts print it: filesystem bytes read as UTF-8, not the code page."""
    return os.fsencode(path).decode("utf-8")


def pe(machine):
    """The headers of a PE file for ``machine``: enough for ``zipkit.machine``."""
    return b"MZ" + bytes(58) + struct.pack("<I", 64) + b"PE\0\0" + \
        struct.pack("<H", machine) + bytes(20)


def bas(name, code=b"Option Explicit\r\n"):
    return f'Attribute VB_Name = "{name}"\r\n'.encode("ascii") + code


def incompressible(size, seed=7):
    """ASCII lines ending in CRLF that do not compress: random printable characters."""
    rng = random.Random(seed)
    out = b""
    while len(out) < size:
        out += bytes(rng.randrange(33, 127) for _ in range(78)) + b"\r\n"
    return out


class KitTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="zipkit-"))
        # A non-ASCII folder: the refusal checks compare this path in the script's UTF-8.
        work = self.tmp
        try:
            jorg = self.tmp / "J\u00f6rg"
            jorg.mkdir()
            work = jorg
        except UnicodeEncodeError:
            pass
        self.build = work / "build"
        self.out = work / "out"
        (self.build / "sidenew").mkdir(parents=True)
        for name, machine in zipkit.DLLS.items():
            (self.build / name).write_bytes(pe(machine))
        for module in zipkit.MODULES:
            folder = self.build / "sidenew" if module == "Stale" else self.build
            (folder / f"{module}.bas").write_bytes(bas(module))
        self.folder = self.out / zipkit.KIT

    def tearDown(self):
        shutil.rmtree(self.tmp)

    def make(self):
        """Stage and zip the kit; return the padding the writer reported."""
        padding = zipkit.stage(self.build, self.out, "c0ffee")
        zipkit.write_zip(self.folder, self.out / zipkit.ZIP)
        return padding

    def rezip(self):
        """KIT.txt and the zip again, after a planted change to the folder."""
        (self.folder / "KIT.txt").write_bytes(zipkit.kit_text(self.folder, "c0ffee"))
        zipkit.write_zip(self.folder, self.out / zipkit.ZIP)

    def problems(self, padding=None):
        return zipkit.check(self.build, self.out, "c0ffee", padding)[0]

    def tree_bytes(self, root):
        """``{relative path: bytes}`` of every file under ``root``."""
        return {p.relative_to(root).as_posix(): p.read_bytes()
                for p in root.rglob("*") if p.is_file()}

    def assertProblem(self, text, padding=None):
        found = self.problems(padding)
        self.assertTrue(any(text in p for p in found), f"no {text!r} in {found}")

    def test_good_kit_passes(self):
        """The kit as built passes, and the notes say which readers ran."""
        self.make()
        problems, notes = zipkit.check(self.build, self.out, "c0ffee")
        self.assertEqual(problems, [])
        self.assertEqual(len(notes), 1)
        self.assertIn("readbook.py", notes[0])
        self.assertEqual(zipkit.kit_files(self.folder), zipkit.expected_files())
        self.assertNotIn("modules/Gone.dll", zipkit.expected_files())
        self.assertNotIn("Gone.dll", zipkit.expected_files())

    def test_same_bytes_twice(self):
        """Two runs on the same build give the same zip."""
        self.make()
        first = (self.out / zipkit.ZIP).read_bytes()
        self.make()
        self.assertEqual((self.out / zipkit.ZIP).read_bytes(), first)

    def test_extra_file(self):
        """Seen to fail with the file-list guard removed."""
        self.make()
        (self.folder / "Accept.pdb").write_bytes(b"debug")
        self.rezip()
        self.assertProblem("the zip holds")

    def test_missing_dll(self):
        """Seen to fail with the file-list guard removed."""
        self.make()
        (self.folder / "Stale.dll").unlink()
        self.rezip()
        self.assertProblem("the zip holds")

    def test_one_byte_changed_in_a_module(self):
        """The workbook's Accept module differs from modules/Accept.bas by one byte.
        Seen to fail with the module-bytes guard removed."""
        self.make()
        modules = [(m, b"Option Explicit\r\n") for m in zipkit.MODULES]
        modules[1] = ("Accept", b"Option Explicip\r\n")
        data, _ = zipkit.writer_padding(modules)
        (self.folder / "Acceptance.xlsm").write_bytes(data)
        self.rezip()
        found = self.problems()
        self.assertTrue(any(p.startswith("readbook.py: module Accept") for p in found), found)
        self.assertEqual(len([p for p in found if "module Accept" in p]),
                         2 if zipkit.olevba_modules(data) is not None else 1, found)

    def test_x64_bits(self):
        """Seen to fail with the machine guard removed."""
        (self.build / "Bits.dll").write_bytes(pe(zipkit.X64))
        self.make()
        self.assertProblem("Bits.dll has machine 0x8664, want 0x14c")

    def test_not_a_dll(self):
        """Seen to fail with the machine guard removed."""
        (self.build / "MyLib.dll").write_bytes(b"MZ")
        self.make()
        self.assertProblem("MyLib.dll has machine none, want 0x8664")

    def test_staged_differs_from_build(self):
        """A module staged and zipped consistently, but not the one built.
        Seen to fail with the as-built guard removed."""
        self.make()
        (self.build / "sidenew" / "Stale.bas").write_bytes(bas("Stale", b"Dim x\r\n"))
        self.assertProblem("modules/Stale.bas differs from the built")

    def test_kit_digest(self):
        """Seen to fail with the kit-digest guard removed."""
        self.make()
        (self.folder / "README.txt").write_bytes(
            (self.folder / "README.txt").read_bytes() + b"more\r\n")
        zipkit.write_zip(self.folder, self.out / zipkit.ZIP)
        self.assertProblem("KIT.txt: the SHA-256 of README.txt does not match")

    def test_kit_commit(self):
        self.make()
        found = zipkit.check(self.build, self.out, "beef")[0]
        self.assertIn("KIT.txt does not name commit beef", found)

    def test_sheet_names(self):
        """Seen to fail with the sheets guard removed."""
        self.make()
        modules = [(m, b"Option Explicit\r\n") for m in zipkit.MODULES]
        data = zipkit.workbook_bytes(("Results", "Other"), modules)
        (self.folder / "Acceptance.xlsm").write_bytes(data)
        self.rezip()
        self.assertProblem("workbook sheets are ('Results', 'Other')")

    def test_readme_lf(self):
        """Seen to fail with the readme-crlf guard removed."""
        self.make()
        text = (self.folder / "README.txt").read_bytes().replace(b"\r\n", b"\n")
        (self.folder / "README.txt").write_bytes(text)
        self.rezip()
        self.assertProblem("README.txt has a line not ending in CRLF")

    def test_readme_limits_follow_rows(self):
        """The staged README uses the budgets from the formatted row table.

        Saw fail first: the line-based reader found 0 of 14 risky rows after nph.
        A hand-written table omitted z-special, and dropping the last entry omitted z-swap.
        Adding z-cost or z-loop without its expected budget made the lists differ.
        Saw fail first: with 7 s added to every budget in risky_limits, the list check failed
        (120 != 127 for j-names); with that check removed, the README words check failed
        (j-names has no line with its limit).
        """
        self.make()
        staged = (self.folder / "README.txt").read_text(encoding="ascii")
        self.assertNotIn("@risky-limits@", staged)
        source = (zipkit.README.parent / "rows.nim").read_text(encoding="utf-8")
        # The expected pairs are written out here, not taken from zipkit.risky_limits: a change
        # inside that function must fail, not change what the test expects.
        expected = [
            ("j-names", 120), ("z-special", 30), ("z-make", 120), ("z-put", 300),
            ("z-read", 300), ("z-return", 120), ("z-twice", 120), ("z-writeback", 120),
            ("z-close", 120), ("z-cost", 120), ("z-loop", 300), ("z-swap-first", 30),
            ("z-swap-cell", 30), ("z-freed", 30), ("z-swap", 30), ("j-xlm", 120),
        ]
        self.assertEqual(zipkit.risky_limits(source), expected)
        for row_id, budget in expected:
            entry = re.compile(r"(^|\s)" + re.escape(row_id) + r"\s+" +
                               re.escape(zipkit.limit_words(budget)) + r"(\s|$)")
            self.assertTrue(any(entry.search(line) for line in staged.splitlines()),
                            row_id + " has no line with its limit:\n" + staged)
        scratch = self.tmp / "rows.nim"
        updated, count = re.subn(r'(id: "z-put",\s*kind: rkRisky,\s*budget: )300,',
                                 r'\g<1>600,', source)
        self.assertEqual(count, 1)
        scratch.write_text(updated, encoding="utf-8")
        out2 = self.tmp / "out2"
        zipkit.stage(self.build, out2, "c0ffee", scratch)
        changed = (out2 / zipkit.KIT / "README.txt").read_text(encoding="ascii")
        self.assertNotEqual(changed, staged)
        put = [line for line in changed.splitlines() if "z-put" in line]
        self.assertTrue(put and "10 minutes" in put[0], changed)
        self.assertNotIn("10 minutes", staged)

    def test_risky_row_without_budget_fails(self):
        """Saw fail first: removing the limits-count guard let a missing budget pass."""
        row = 'Row(id: "z-put", kind: rkRisky, budget: 300, vba: @[])'
        self.assertEqual(zipkit.risky_limits(row), [("z-put", 300)])
        missing_budget = 'Row(id: "z-read", kind: rkRisky, vba: @[])'
        with self.assertRaises(ValueError) as caught:
            zipkit.risky_limits(row + ',\n' + missing_budget)
        self.assertIn("read 1 risky rows of 2", str(caught.exception))

    def test_readme_edited_after_build(self):
        """The staged README must be what readme_text() renders now: an added line that keeps
        every name, the CRLF ends and the time table still fails the check. Seen to fail with
        the readme-render guard removed."""
        self.make()
        text = (self.folder / "README.txt").read_bytes()
        (self.folder / "README.txt").write_bytes(text + b"Added by hand.\r\n")
        self.rezip()
        self.assertProblem("README.txt differs from README.md with the time table of rows.nim")

    def test_readme_names_unstaged_file(self):
        """A file name the README gives must be staged.
        Seen to fail when check_readme only required a fixed word list: AlsoMissing.bas
        was not a problem."""
        self.make()
        text = (self.folder / "README.txt").read_bytes()
        text = text.replace(b"Acceptance.bas", b"Acceptance.bas AlsoMissing.bas", 1)
        (self.folder / "README.txt").write_bytes(text)
        self.rezip()
        self.assertProblem("README.txt names AlsoMissing.bas, which is not staged")

    def test_readme_names_every_handled_file(self):
        """A staged file the owner opens or imports must be named.
        Seen to fail when check_readme did not require the staged .bas files."""
        self.make()
        text = (self.folder / "README.txt").read_bytes().replace(b"Gone.bas", b"Gone")
        (self.folder / "README.txt").write_bytes(text)
        self.rezip()
        self.assertProblem("README.txt does not name Gone.bas")

    def test_changed_workbook_is_kept(self):
        """A workbook whose SHA-256 is not the one KIT.txt records is refused: one line that
        names the file and says to move it, non-zero, no traceback, and every file under the
        output folder is byte-for-byte as before.
        Seen to fail before the returned guard: the command exited 0 and printed
        ``zipkit.py: checked ... 14 files as built``. Seen to fail with the pipe decoded as
        cp1252: the path compared as JÃ¶rg."""
        self.make()
        book = self.folder / "Acceptance.xlsm"
        book.write_bytes(book.read_bytes() + b"saved-in-excel")
        (self.out / "keep-me.txt").write_bytes(b"leave this")
        before = self.tree_bytes(self.out)
        proc = subprocess.run(
            [sys.executable, "-B", str(Path(zipkit.__file__).resolve()),
             str(self.build), str(self.out), "c0ffee"],
            capture_output=True, text=True, encoding="utf-8")
        text = proc.stdout + proc.stderr
        self.assertNotEqual(proc.returncode, 0, text)
        self.assertNotEqual(proc.returncode, 2, text)
        self.assertNotIn("Traceback", text)
        lines = [line for line in text.splitlines() if line.strip()]
        self.assertEqual(lines, [
            "zipkit.py: " + utf8_path(book) +
            " was changed after the kit was built; move it to build again"],
            text)
        self.assertEqual(self.tree_bytes(self.out), before)

    def test_untouched_earlier_build_is_replaced(self):
        """An earlier build whose workbook still matches KIT.txt is replaced."""
        self.make()
        old_kit = (self.folder / "KIT.txt").read_bytes()
        (self.build / "MyLib.dll").write_bytes(pe(zipkit.X64) + b"v2")
        zipkit.stage(self.build, self.out, "c0ffee")
        self.assertEqual((self.folder / "MyLib.dll").read_bytes(), pe(zipkit.X64) + b"v2")
        self.assertNotEqual((self.folder / "KIT.txt").read_bytes(), old_kit)
        self.assertTrue((self.folder / "Acceptance.xlsm").is_file())

    def test_folder_without_kit_txt_is_replaced(self):
        """A half-built folder with no KIT.txt is rebuilt."""
        self.make()
        (self.folder / "KIT.txt").unlink()
        (self.folder / "Acceptance.xlsm").write_bytes(b"half-built")
        zipkit.stage(self.build, self.out, "c0ffee")
        self.assertNotEqual((self.folder / "Acceptance.xlsm").read_bytes(), b"half-built")
        self.assertIn(b"commit c0ffee", (self.folder / "KIT.txt").read_bytes())

    def test_kit_txt_without_workbook_is_replaced(self):
        """KIT.txt that does not list the workbook does not block a rebuild."""
        self.make()
        (self.folder / "KIT.txt").write_bytes(b"commit c0ffee\r\n")
        (self.folder / "Acceptance.xlsm").write_bytes(b"half-built")
        zipkit.stage(self.build, self.out, "c0ffee")
        self.assertNotEqual((self.folder / "Acceptance.xlsm").read_bytes(), b"half-built")

    def test_keep_returned_writes_nothing(self):
        """``--keep-returned`` refuses a changed workbook and writes nothing.
        Seen to fail with the --keep-returned print removed: the command exited 0. Seen to
        fail with the pipe decoded as cp1252: the path compared as JÃ¶rg."""
        folder = self.out / zipkit.KIT
        folder.mkdir(parents=True)
        book = folder / "Acceptance.xlsm"
        book.write_bytes(b"saved-in-excel")
        listed = "0" * 64
        (folder / "KIT.txt").write_bytes(f"{listed}  Acceptance.xlsm\r\n".encode("ascii"))
        (self.out / "keep-me.txt").write_bytes(b"leave this")
        before = self.tree_bytes(self.out)
        proc = subprocess.run(
            [sys.executable, "-B", str(Path(zipkit.__file__).resolve()),
             "--keep-returned", str(self.out)],
            capture_output=True, text=True, encoding="utf-8")
        text = proc.stdout + proc.stderr
        self.assertEqual(proc.returncode, 1, text)
        self.assertNotIn("Traceback", text)
        lines = [line for line in text.splitlines() if line.strip()]
        self.assertEqual(lines, [
            "zipkit.py: " + utf8_path(book) +
            " was changed after the kit was built; move it to build again"],
            text)
        self.assertEqual(self.tree_bytes(self.out), before)

    def test_nim_acceptance_kit_refuses_before_build(self):
        """``nim acceptanceKit`` refuses a changed workbook before it creates ``build/``.
        Seen to fail with the returned-quit guard removed: the task created ``build/``. Seen
        to fail with the pipe decoded as cp1252: the path compared as JÃ¶rg."""
        folder = self.out / zipkit.KIT
        folder.mkdir(parents=True)
        book = folder / "Acceptance.xlsm"
        book.write_bytes(b"saved-in-excel")
        (folder / "KIT.txt").write_bytes(
            ("0" * 64 + "  Acceptance.xlsm\r\n").encode("ascii"))
        (self.out / "keep-me.txt").write_bytes(b"leave this")
        before = self.tree_bytes(self.out)
        root = Path(__file__).resolve().parents[2]
        xdg = self.tmp / "xdg"
        env = os.environ.copy()
        env["NIMVBA_KIT_OUT"] = str(self.out)
        env["XDG_CACHE_HOME"] = str(xdg / "cache")
        env["XDG_CONFIG_HOME"] = str(xdg / "config")
        env["XDG_DATA_HOME"] = str(xdg / "data")
        env["XDG_STATE_HOME"] = str(xdg / "state")
        env.pop("WAYLAND_DISPLAY", None)
        # --skipParentCfg:on matters only in a git worktree nested inside the main
        # checkout: no test in a flat clone fails without it.
        proc = subprocess.Popen(
            ["nim", "--skipParentCfg:on", "--hints:off", "--warnings:off", "acceptanceKit"],
            cwd=root, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8")
        try:
            deadline = time.time() + 60
            while proc.poll() is None and time.time() < deadline:
                if (self.out / "build").exists():
                    proc.kill()
                    proc.communicate(timeout=10)
                    self.fail("nim acceptanceKit wrote build/ before refusing")
                time.sleep(0.05)
            if proc.poll() is None:
                proc.kill()
                proc.communicate(timeout=10)
                self.fail("nim acceptanceKit did not refuse within 60s")
            stdout, stderr = proc.communicate(timeout=10)
        finally:
            if proc.poll() is None:
                proc.kill()
                proc.communicate(timeout=10)
        text = (stdout or "") + (stderr or "")
        self.assertNotEqual(proc.returncode, 0, text)
        self.assertNotEqual(proc.returncode, 2, text)
        self.assertNotIn("Traceback", text)
        self.assertNotIn("Error: unhandled exception", text)
        lines = [line for line in text.splitlines() if line.strip()]
        self.assertEqual(lines, [
            "zipkit.py: " + utf8_path(book) +
            " was changed after the kit was built; move it to build again"],
            text)
        self.assertFalse((self.out / "build").exists())
        self.assertEqual(self.tree_bytes(self.out), before)

    def test_padded_module(self):
        """A module whose last window does not compress is in the workbook padded; the
        check expects exactly the padding the writer reported, or asks the writer again.
        Seen to fail with the padding left out of ``want`` in check_workbook."""
        (self.build / "Accept.bas").write_bytes(bas("Accept", incompressible(3900)))
        padding = self.make()
        self.assertIn("Accept", padding)
        self.assertEqual(self.problems(padding), [])
        self.assertEqual(self.problems(), [])
        self.assertProblem("module Accept in the workbook differs", {})


if __name__ == "__main__":
    unittest.main()
