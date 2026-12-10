#!/usr/bin/env python3
"""Tests of zipkit.py on a small kit: fake DLLs that are only a PE header, and
short modules. Each planted defect must fail the check with its own message.

    python3 -B test_zipkit.py
"""

import random
import shutil
import struct
import sys
import tempfile
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import zipkit  # noqa: E402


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
        self.build = self.tmp / "build"
        self.out = self.tmp / "out"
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
        """The staged README's time table comes from the risky rows' budgets.
        Seen to fail when README.txt was a copy of the hand-written table: z-special
        was absent."""
        self.make()
        staged = (self.folder / "README.txt").read_text(encoding="ascii")
        self.assertNotIn("@risky-limits@", staged)
        source = (zipkit.README.parent / "rows.nim").read_text(encoding="utf-8")
        risky = []
        for line in source.splitlines():
            if "rkRisky" not in line or 'id: "' not in line or "budget:" not in line:
                continue
            row_id = line.split('id: "', 1)[1].split('"', 1)[0]
            budget = int(line.split("budget:", 1)[1].split(",", 1)[0].strip())
            risky.append((row_id, budget))
        self.assertIn("z-special", [row_id for row_id, _ in risky])
        for row_id, _ in risky:
            self.assertIn(row_id, staged, staged)
        scratch = self.tmp / "rows.nim"
        old = 'id: "z-put", kind: rkRisky, budget: 300'
        self.assertIn(old, source)
        scratch.write_text(source.replace(old, 'id: "z-put", kind: rkRisky, budget: 600', 1))
        out2 = self.tmp / "out2"
        zipkit.stage(self.build, out2, "c0ffee", scratch)
        changed = (out2 / zipkit.KIT / "README.txt").read_text(encoding="ascii")
        self.assertNotEqual(changed, staged)
        put = [line for line in changed.splitlines() if "z-put" in line]
        self.assertTrue(put and "10 minutes" in put[0], changed)
        self.assertNotIn("10 minutes", staged)

    def test_wrapped_risky_row_fails(self):
        """A risky row whose kind is wrapped off its budget line is not read silently: the
        reader fails and says how many rows it read. Seen to fail with the limits-count guard
        removed: the table then had one row fewer and no error."""
        source = (zipkit.README.parent / "rows.nim").read_text(encoding="utf-8")
        total = len(zipkit.risky_limits(source))
        old = 'id: "z-put", kind: rkRisky, budget: 300'
        self.assertIn(old, source)
        wrapped = source.replace(old, 'id: "z-put",\n      kind: rkRisky,\n      budget: 300', 1)
        with self.assertRaises(ValueError) as caught:
            zipkit.risky_limits(wrapped)
        self.assertIn(f"read {total - 1} risky rows of {total}", str(caught.exception))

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
