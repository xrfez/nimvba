#!/usr/bin/env python3
"""Tests of vbaproject.py, xlsm.py and readbook.py; tests/tworkbook.nim runs them.

    python3 examples/acceptance/book/test_book.py [-v] [TestCase.test_name...]

The structural tests read the bytes with their own small parser, not with
vbaproject's reader, so a mistake shared by writer and reader still fails.
Each test was seen to fail first, on the change named in its docstring.
"""

import hashlib
import io
import random
import struct
import sys
import tempfile
import traceback
import unittest
import zipfile
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from xml.etree import ElementTree

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import readbook  # noqa: E402
import vbaproject  # noqa: E402
import xlsm  # noqa: E402
from vbaproject import (DOCUMENT, ENDOFCHAIN, FATSECT, FREESECT, NOSTREAM,  # noqa: E402
                        STANDARD, Storage, Stream)

# MS-OVBA 3.2.1 to 3.2.3: the worked compression examples.
EXAMPLES = [
    (b"abcdefghijklmnopqrstuv.",
     "01 19 B0 00 61 62 63 64 65 66 67 68 00 69 6A 6B 6C 6D 6E 6F 70 00 71 72 73 74 75 76 2E"),
    (b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa",
     "01 2F B0 00 23 61 61 61 62 63 64 65 82 66 00 70 61 67 68 69 6A 01 38 08 61 6B 6C 00 30 "
     "6D 6E 6F 70 06 71 02 70 04 10 72 73 74 75 76 10 77 78 79 7A 00 3C"),
    (b"a" * 73, "01 03 B0 02 61 45 00"),
]
TWO = [("Kit", b"Option Explicit\r\n' one\r\n"), ("Rows", b"' two\r\n")]
# SHA-256 of workbook_bytes(["Results", "Data"], TWO); changes with any byte of the format.
PINNED = "d510e81715aab0c81ce49b02514956da5f1bca26d47a8dded51d4460eae45c8b"


def scratch_folder(case):
    """A temporary folder removed when ``case`` ends."""
    folder = tempfile.TemporaryDirectory()
    case.addCleanup(folder.cleanup)
    return Path(folder.name)


def lines(count):
    return b"".join(b"' line %d of the module\r\n" % i for i in range(count))


def printable_crlf(length, rng):
    """ASCII text of ``length`` bytes whose lines end in CRLF. ``length`` 1 cannot."""
    if length == 0:
        return b""
    out = bytearray()
    while len(out) < length - 2:
        if rng.randrange(24) == 0 and len(out) + 2 <= length - 2:
            out += b"\r\n"
        else:
            out.append(rng.randint(32, 126))
    out += b"\r\n"
    return bytes(out)


def reported_padding(stderr, name):
    """Byte counts from ``module <name>: padded N bytes`` lines."""
    prefix = f"module {name}: padded "
    counts = []
    for line in stderr.splitlines():
        if line.startswith(prefix) and line.endswith(" bytes"):
            counts.append(int(line[len(prefix):-len(" bytes")]))
    return counts


# The fuzz test's parts: one fixed seed each, FUZZ_PER_PART sources per part.
FUZZ_SEEDS = (20261210, 20261211, 20261212, 20261213)
FUZZ_PER_PART = 5000
_check = unittest.TestCase()  # its assert methods, for a worker, which is no test case


def fuzz_part(seed):
    """Round-trip FUZZ_PER_PART random sources drawn from ``seed``.

    Runs in a worker process, so it is a module-level function and needs nothing
    from the parent. Returns ``(padded, index, failure)``: how many sources were
    padded, and for a source that failed its index and traceback, else None.
    """
    rng = random.Random(seed)
    padded = 0
    index = 0
    try:
        for index in range(FUZZ_PER_PART):
            length = rng.randrange(0, 9001)
            if length == 1:
                length = 0
            source = printable_crlf(length, rng)
            err = io.StringIO()
            with redirect_stderr(err):
                data = vbaproject.build_project([("Mod", source)])
            counts = reported_padding(err.getvalue(), "Mod")
            code = next(m.code for m in vbaproject.read_project(data)[0] if m.name == "Mod")
            _check.assertTrue(code.startswith(source), index)
            pad = code[len(source):]
            _check.assertEqual(len(pad), counts[0] if counts else 0, index)
            _check.assertEqual(code, source + pad)
            _check.assertTrue(code.isascii() and b"\0" not in code, index)
            if code:
                _check.assertTrue(code.endswith(b"\r\n") or pad == b" ", index)
            _check.assertIn(pad.replace(b"\r\n", b""), (b"", b" "))
            if counts:
                header = len(b'Attribute VB_Name = "Mod"\r\n')
                _check.assertEqual(len(pad), (4096 - (header + length) % 4096) % 4096)
                _check.assertEqual((header + length + len(pad)) % 4096, 0)
                padded += 1
    except Exception:
        return padded, index, traceback.format_exc()
    return padded, None, None


# ---------------------------------------------------------------------------
# An independent reading of a version 3 compound file
# ---------------------------------------------------------------------------

class Raw:
    """The header, FAT, mini FAT and directory of a compound file, parsed here."""

    def __init__(self, data):
        self.data = data
        self.header = struct.unpack_from("<8s16sHHHHH6sIIIIIIIII", data, 0)
        self.difat = struct.unpack_from("<109I", data, 76)
        self.fat = []
        for sector in self.difat[:self.header[9]]:
            self.fat += struct.unpack_from("<128I", data, 512 * (sector + 1))
        self.entries = []
        for sector in self.chain(self.header[10]):
            for i in range(4):
                fields = struct.unpack_from("<64sHBBIII16sIQQIQ", data,
                                            512 * (sector + 1) + 128 * i)
                self.entries.append(fields)
        self.minifat = []
        for sector in self.chain(self.header[13]):
            self.minifat += struct.unpack_from("<128I", data, 512 * (sector + 1))

    @staticmethod
    def walk(table, first):
        found = []
        while first != ENDOFCHAIN:
            assert first not in found and len(found) < len(table), f"chain loops at {first}"
            found.append(first)
            first = table[first]
        return found

    def chain(self, first):
        return self.walk(self.fat, first)

    def name(self, entry):
        return entry[0][:entry[1] - 2].decode("utf-16-le")

    def children(self, index):
        """Directory indexes under ``index`` in tree order."""
        out = []

        def visit(node):
            if node != NOSTREAM:
                visit(self.entries[node][4])
                out.append(node)
                visit(self.entries[node][5])
        visit(self.entries[index][6])
        return out

    def stream(self, index):
        entry = self.entries[index]
        if entry[12] < 4096:
            root = self.entries[0]
            mini = b"".join(self.data[512 * (s + 1):512 * (s + 2)]
                            for s in self.chain(root[11]))
            data = b"".join(mini[64 * s:64 * (s + 1)] for s in self.walk(self.minifat,
                                                                           entry[11]))
        else:
            data = b"".join(self.data[512 * (s + 1):512 * (s + 2)] for s in self.chain(entry[11]))
        return data[:entry[12]]

    def path(self, *names):
        index = 0
        for name in names:
            index = [i for i in self.children(index) if self.name(self.entries[i]) == name][0]
        return index


def project(modules=TWO, sheets=("Sheet1", "Sheet2")):
    return Raw(vbaproject.build_project(modules, sheets))


# ---------------------------------------------------------------------------
# Compression
# ---------------------------------------------------------------------------

def reference_compress(data):
    """MS-OVBA 2.4.1.3.6 written out position by position, with candidates
    at earlier token starts (see vbaproject._compress_chunk)."""
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        end = min(start + 4096, len(data))
        body = bytearray()
        current = start
        starts = []
        while current < end:
            flag_at = len(body)
            body.append(0)
            flags = 0
            for index in range(8):
                if current >= end:
                    break
                best_length = best = 0
                for candidate in reversed(starts):
                    length = 0
                    while current + length < end and \
                            data[candidate + length] == data[current + length]:
                        length += 1
                    if length > best_length:
                        best_length, best = length, candidate
                starts.append(current)
                if best_length >= 3:
                    bits = max((current - start - 1).bit_length(), 4)
                    length = min(best_length, (0xFFFF >> bits) + 3)
                    body += struct.pack("<H", ((current - best - 1) << (16 - bits)) |
                                        (length - 3))
                    flags |= 1 << index
                    current += length
                else:
                    body.append(data[current])
                    current += 1
            body[flag_at] = flags
        if len(body) > 4096:
            out += struct.pack("<H", 0x3FFF) + data[start:end]
        else:
            out += struct.pack("<H", 0xB000 | (len(body) - 1)) + body
    return bytes(out)


class Compression(unittest.TestCase):
    def test_examples_compress(self):
        """Fails when the copy-token offset is not decremented by 1."""
        for text, packed in EXAMPLES:
            self.assertEqual(vbaproject.compress(text).hex(" ").upper(), packed)

    def test_examples_decompress(self):
        """Fails when the length mask is taken from 0xFFF instead of the bit count."""
        for text, packed in EXAMPLES:
            self.assertEqual(vbaproject.decompress(bytes.fromhex(packed)), text)

    def test_matches_the_position_by_position_form(self):
        """Fails when the binary search of the match length stops a step early."""
        rng = random.Random(1)
        for _ in range(60):
            alphabet = bytes(rng.sample(range(32, 127), rng.randint(2, 12)))
            data = bytes(rng.choice(alphabet) for _ in range(rng.randint(0, 9000)))
            self.assertEqual(vbaproject.compress(data), reference_compress(data))
        self.assertEqual(vbaproject.decompress(vbaproject.compress(lines(5000))), lines(5000))

    def test_full_block_that_does_not_compress_is_raw(self):
        """Fails when an incompressible full block is refused instead of stored raw."""
        data = random.Random(2).randbytes(4096) + b"abc"
        packed = vbaproject.compress(data)
        self.assertEqual(packed[1:3], b"\xff\x3f")
        self.assertEqual(vbaproject.decompress(packed), data)

    def test_short_block_that_does_not_compress_is_refused(self):
        """Guard short-raw. Without it a raw block shorter than 4096 bytes is written."""
        with self.assertRaisesRegex(ValueError, "do not compress"):
            vbaproject.compress(random.Random(3).randbytes(4000))

    def test_malformed_containers_are_refused(self):
        """Guards container-signature, chunk-signature and copy-offset."""
        with self.assertRaisesRegex(ValueError, "start with 0x01"):
            vbaproject.decompress(b"\x02\x19\xb0")
        with self.assertRaisesRegex(ValueError, "signature 2"):
            vbaproject.decompress(b"\x01\x19\xa0\x00abcdefgh")
        # The first byte of a chunk is a literal; a token reaching 2 back is outside it.
        with self.assertRaisesRegex(ValueError, "reaches 2 bytes back"):
            vbaproject.decompress(b"\x01\x03\xb0\x02a\x00\x10")


# ---------------------------------------------------------------------------
# The compound file
# ---------------------------------------------------------------------------

class CompoundFile(unittest.TestCase):
    def test_header(self):
        """Fails when the minor version is written as 0x003B."""
        raw = project()
        h = raw.header
        self.assertEqual(h[0], bytes.fromhex("D0CF11E0A1B11AE1"))
        self.assertEqual(h[1], bytes(16))
        self.assertEqual(h[2:7], (0x003E, 0x0003, 0xFFFE, 9, 6))  # 512 and 64 bytes
        self.assertEqual(h[7], bytes(6))
        self.assertEqual(h[8], 0)  # directory sector count: 0 in version 3
        self.assertEqual(h[11], 0)  # transaction signature
        self.assertEqual(h[12], 4096)  # mini stream cutoff
        self.assertEqual((h[15], h[16]), (ENDOFCHAIN, 0))  # no DIFAT sectors
        self.assertEqual(raw.difat[:h[9]], tuple(range(h[9])))
        self.assertTrue(all(s == FREESECT for s in raw.difat[h[9]:]))
        self.assertEqual(len(raw.data) % 512, 0)

    def test_every_sector_is_in_one_chain_that_ends(self):
        """Fails when the last sector of each chain points to the next sector."""
        raw = project([("Big", lines(5000))] + TWO)
        sectors = (len(raw.data) - 512) // 512
        used = [s for s in range(raw.header[9]) if raw.fat[s] == FATSECT]
        self.assertEqual(used, list(range(raw.header[9])))
        starts = [raw.header[10], raw.header[13], raw.entries[0][11]]
        starts += [e[11] for e in raw.entries if e[2] == 2 and e[12] >= 4096]
        for first in starts:
            chain = raw.chain(first)
            self.assertEqual(raw.fat[chain[-1]], ENDOFCHAIN)
            used += chain
        self.assertEqual(sorted(used), list(range(sectors)))
        self.assertTrue(all(s == FREESECT for s in raw.fat[sectors:]))
        mini = [s for e in raw.entries if e[2] == 2 and e[12] < 4096
                for s in raw.walk(raw.minifat, e[11])]
        self.assertEqual(sorted(mini), list(range(len(mini))))
        self.assertTrue(all(s == FREESECT for s in raw.minifat[len(mini):]))

    def test_directory_entries(self):
        """Fails when a stream's size is rounded up to its sectors."""
        modules = [("Big", lines(5000))] + TWO
        raw = project(modules)
        root = raw.entries[0]
        self.assertEqual((raw.name(root), root[2]), ("Root Entry", 5))
        self.assertEqual(root[12], 64 * len([s for s in raw.minifat if s != FREESECT]))
        names = {raw.name(raw.entries[i]): i for i in raw.children(0)}
        self.assertEqual(sorted(names), ["PROJECT", "PROJECTwm", "VBA"])
        vba = raw.entries[names["VBA"]]
        self.assertEqual((vba[2], vba[11], vba[12]), (1, 0, 0))  # storage: no sectors
        inside = sorted(raw.name(raw.entries[i]) for i in raw.children(names["VBA"]))
        self.assertEqual(inside, sorted(["dir", "_VBA_PROJECT", "ThisWorkbook", "Sheet1",
                                         "Sheet2", "Big", "Kit", "Rows"]))
        for entry in raw.entries:
            if entry[2] == 0:
                self.assertEqual(entry[0], bytes(64))
                self.assertEqual(entry[4:7], (NOSTREAM, NOSTREAM, NOSTREAM))
                continue
            name = raw.name(entry)
            self.assertEqual(entry[1], 2 * len(name) + 2)
            self.assertEqual(entry[0][2 * len(name):], bytes(64 - 2 * len(name)))
            self.assertEqual(entry[7:11], (bytes(16), 0, 0, 0))  # class id, state, times
            if entry[2] == 2:
                self.assertEqual(entry[6], NOSTREAM)
        big = raw.entries[raw.path("VBA", "Big")]
        self.assertGreaterEqual(big[12], 4096)
        self.assertEqual(big[12], len(raw.stream(raw.path("VBA", "Big"))))
        self.assertEqual(len(raw.chain(big[11])), -(-big[12] // 512))
        self.assertEqual(vbaproject.decompress(raw.stream(raw.path("VBA", "Big"))),
                         b'Attribute VB_Name = "Big"\r\n' + lines(5000))

    def test_directory_is_a_red_black_tree(self):
        """Fails when every node is written black."""
        for count in range(1, 40):
            raw = Raw(vbaproject.build_cfb([Stream(f"S{i}", b"x") for i in range(count)]))
            self.assertEqual(raw.entries[raw.entries[0][6]][3], 1)  # the tree's root is black

            def black_height(node):
                if node == NOSTREAM:
                    return 1
                entry = raw.entries[node]
                for child in entry[4:6]:
                    if child != NOSTREAM and entry[3] == 0:
                        self.assertEqual(raw.entries[child][3], 1, f"red under red, {count}")
                left, right = black_height(entry[4]), black_height(entry[5])
                self.assertEqual(left, right, f"black heights differ, {count} entries")
                return left + entry[3]
            black_height(raw.entries[0][6])
            order = [vbaproject.name_key(raw.name(raw.entries[i])) for i in raw.children(0)]
            self.assertEqual(order, sorted(order))
            self.assertEqual(len(order), count)

    def test_names_compare_by_length_then_upper_case(self):
        """Fails when names are sorted as plain text."""
        keys = sorted(["VBA", "PROJECT", "PROJECTwm", "dir", "_VBA_PROJECT", "Sheet1"],
                      key=vbaproject.name_key)
        self.assertEqual(keys, ["dir", "VBA", "Sheet1", "PROJECT", "PROJECTwm", "_VBA_PROJECT"])

    def test_more_fat_than_the_header_holds_is_refused(self):
        """Guard difat."""
        with self.assertRaisesRegex(ValueError, "FAT sectors"):
            vbaproject.build_cfb([Stream("Big", bytes(110 * 128 * 512))])

    def test_reader_refuses_what_is_not_a_compound_file(self):
        """Guards cfb-signature and chain."""
        data = bytearray(vbaproject.build_project(TWO))
        with self.assertRaisesRegex(ValueError, "signature"):
            vbaproject.CompoundFile(b"PK" + bytes(data[2:]))
        # The directory chain's first sector pointing to itself loops.
        first = struct.unpack_from("<I", data, 48)[0]
        struct.pack_into("<I", data, 512 + 4 * first, first)
        with self.assertRaisesRegex(ValueError, "longer than"):
            vbaproject.CompoundFile(bytes(data))


# ---------------------------------------------------------------------------
# The VBA project
# ---------------------------------------------------------------------------

def records(stream):
    return [(r.id, r.size) for r in vbaproject.dir_records(vbaproject.decompress(stream))]


class Project(unittest.TestCase):
    def test_round_trip(self):
        """Fails when the module stream holds the source without its attribute line."""
        modules = [("Empty", b""), ("Five", lines(5000)), ("A" + "b" * 30, b"' x\r\n")]
        found, code_page = vbaproject.read_project(vbaproject.build_project(modules))
        self.assertEqual(code_page, 1252)
        self.assertEqual([(m.name, m.stream, m.kind, m.offset) for m in found], [
            ("ThisWorkbook", "ThisWorkbook", DOCUMENT, 0), ("Sheet1", "Sheet1", DOCUMENT, 0),
            ("Sheet2", "Sheet2", DOCUMENT, 0)] + [(n, n, STANDARD, 0) for n, _ in modules])
        for module, (name, code) in zip(found[3:], modules):
            self.assertEqual(module.code, code)
            self.assertEqual(module.source, b'Attribute VB_Name = "%s"\r\n' % name.encode() + code)

    def test_document_modules(self):
        """Fails when a sheet's module carries the workbook's VB_Base."""
        found, _ = vbaproject.read_project(vbaproject.build_project([]))
        expected = {"ThisWorkbook": "00020819", "Sheet1": "00020820", "Sheet2": "00020820"}
        for module in found:
            head = module.source.decode("ascii").split("\r\n")
            self.assertEqual(head[:2], [
                f'Attribute VB_Name = "{module.name}"',
                f'Attribute VB_Base = "0{{{expected[module.name]}-0000-0000-C000-000000000046}}"'])
            self.assertEqual(len(head), 9)
            self.assertEqual(module.code, b"")

    def test_dir_records_in_the_specified_order(self):
        """Fails when MODULEOFFSET is written before MODULEDOCSTRING."""
        raw = project()
        found = records(raw.stream(raw.path("VBA", "dir")))
        information = [(0x01, 4), (0x02, 4), (0x14, 4), (0x03, 2), (0x04, 10), (0x05, 0),
                       (0x40, 0), (0x06, 0), (0x3D, 0), (0x07, 4), (0x08, 4), (0x09, 4),
                       (0x0C, 0), (0x3C, 0)]
        names = ["ThisWorkbook", "Sheet1", "Sheet2", "Kit", "Rows"]
        modules = [(0x0F, 2), (0x13, 2)]
        for name in names:
            kind = STANDARD if name in ("Kit", "Rows") else DOCUMENT
            modules += [(0x19, len(name)), (0x47, 2 * len(name)), (0x1A, len(name)),
                        (0x32, 2 * len(name)), (0x1C, 0), (0x48, 0), (0x31, 4), (0x1E, 4),
                        (0x2C, 2), (kind, 0), (0x2B, 0)]
        self.assertEqual(found, information + modules + [(0x10, 0)])
        values = {r.id: r.data for r in vbaproject.dir_records(
            vbaproject.decompress(raw.stream(raw.path("VBA", "dir"))))}
        self.assertEqual(values[0x01], struct.pack("<I", 3))  # 64-bit Windows
        self.assertEqual(values[0x02], struct.pack("<I", 0x409))
        self.assertEqual(values[0x14], struct.pack("<I", 0x409))
        self.assertEqual(values[0x03], struct.pack("<H", 1252))
        self.assertEqual(values[0x04], b"VBAProject")
        self.assertEqual(values[0x08], bytes(4))
        self.assertEqual(len(values[0x09]), 6)
        self.assertEqual(values[0x0F], struct.pack("<H", 5))
        self.assertEqual(values[0x31], bytes(4))  # source at offset 0

    def test_vba_project_stream_has_no_cache(self):
        """Fails when the version is written as 0x00B2."""
        raw = project()
        self.assertEqual(raw.stream(raw.path("VBA", "_VBA_PROJECT")).hex(), "cc61ffff000000")

    def test_project_stream(self):
        """Fails when DPB holds no byte for the absent password."""
        raw = project()
        text = raw.stream(raw.path("PROJECT")).decode("ascii")
        self.assertTrue(text.endswith("\r\n"))
        got = text.split("\r\n")
        self.assertEqual(got[0], f'ID="{vbaproject.PROJECT_ID}"')
        self.assertEqual(got[1:6], ["Document=ThisWorkbook/&H00000000",
                                    "Document=Sheet1/&H00000000", "Document=Sheet2/&H00000000",
                                    "Module=Kit", "Module=Rows"])
        self.assertEqual(got[6:8], ['Name="VBAProject"', 'HelpContextID="0"'])
        self.assertEqual([line[:5] for line in got[8:11]], ['CMG="', 'DPB="', 'GC="0'])
        encrypted = [line.split('"')[1] for line in got[8:11]]
        self.assertEqual([vbaproject.decrypt(v) for v in encrypted],
                         [bytes(4), b"\x00", b"\xff"])
        self.assertEqual([len(v) for v in encrypted], [22, 16, 16])
        self.assertEqual(got[11:], ["", "[Host Extender Info]", "&H00000001={3832D640-CF90-"
                                    "11CF-8E43-00A0C911005A};VBE;&H00000000", ""])

    def test_encryption_matches_the_project_key(self):
        """Fails when the project key sums the GUID without its braces."""
        packed = bytes.fromhex(vbaproject.encrypt(b"\x00", seed=0x5A))
        key = sum(vbaproject.PROJECT_ID.encode()) & 0xFF
        self.assertEqual((packed[0], packed[1] ^ packed[0], packed[2] ^ packed[0]),
                         (0x5A, 2, key))
        for seed in range(256):
            self.assertEqual(vbaproject.decrypt(vbaproject.encrypt(b"ab", seed)), b"ab")

    def test_projectwm_stream(self):
        """Fails when the final 0x0000 is left out."""
        raw = project()
        expected = b"".join(n.encode() + b"\0" + n.encode("utf-16-le") + b"\0\0" for n in
                            ["ThisWorkbook", "Sheet1", "Sheet2", "Kit", "Rows"]) + b"\0\0"
        self.assertEqual(raw.stream(raw.path("PROJECTwm")), expected)

    def test_source_refusals(self):
        """Guards ascii, line-ends and attribute: each message names module and line."""
        cases = [(b"' ok\r\n' caf\xe9\r\n", "module M, line 2: byte 0xE9 is not ASCII"),
                 ("' ok\r\n' café\r\n", "module M, line 2: byte 0xC3 is not ASCII"),
                 (b"' ok\r\n' a\n' b\r\n", "module M, line 2: lines end in CRLF"),
                 (b"' a\r' b\r\n", "module M, line 1: lines end in CRLF"),
                 (b"' ok\r\n' no end", "module M, line 2: lines end in CRLF"),
                 (b'Attribute VB_Description = "x"\r\n', "module M, line 1: an Attribute")]
        for source, message in cases:
            with self.assertRaises(ValueError) as caught:
                vbaproject.build_project([("M", source)])
            self.assertTrue(str(caught.exception).startswith(message), str(caught.exception))

    def test_name_refusals(self):
        """Guards name and duplicate."""
        vbaproject.build_project([("A" + "b" * 30, b"")])
        for name in ["A" + "b" * 31, "1st", "Kit Two", "", "Café"]:
            with self.assertRaisesRegex(ValueError, "is not a letter"):
                vbaproject.build_project([(name, b"")])
        for modules in ([("Kit", b""), ("KIT", b"")], [("sheet1", b"")]):
            with self.assertRaisesRegex(ValueError, "used twice"):
                vbaproject.build_project(modules)

    def test_a_module_named_like_a_project_stream_is_refused(self):
        """Guard stream-name. Without it a module named Dir is a second dir stream
        and read_project returns the dir stream as its source. Saw fail first:
        build_project([('Dir', ...)]) succeeded."""
        with self.assertRaisesRegex(ValueError, "module name Dir is a project stream"):
            vbaproject.build_project([("Dir", b"' hi\r\n")])
        for name in ["dir", "DIR", "PROJECT", "PROJECTwm", "ProjectWM",
                     "_VBA_PROJECT", "__SRP_0", "__srp_1"]:
            with self.assertRaisesRegex(ValueError, f"module name {name} is a project stream"):
                vbaproject.build_project([(name, b"' hi\r\n")])
        with self.assertRaisesRegex(ValueError, "module name Dir is a project stream"):
            vbaproject.build_project([], ("Dir", "Sheet2"))
        folder = scratch_folder(self)
        bas = folder / "Dir.bas"
        bas.write_bytes(b"Attribute VB_Name = \"Dir\"\r\n' hi\r\n")
        err = io.StringIO()
        with redirect_stderr(err):
            self.assertEqual(xlsm.main([str(folder / "d.xlsm"), "Results", "Data", str(bas)]), 1)
        self.assertIn("module name Dir is a project stream", err.getvalue())

    def test_incompressible_text_is_padded_to_a_raw_chunk(self):
        """Fails when printable CRLF of 3812 to 3886 bytes is refused instead of
        padded to 4096 and stored raw. Saw fail first: ValueError 'do not compress'."""
        rng = random.Random(3812)
        for length in range(3812, 3887):
            source = printable_crlf(length, rng)
            err = io.StringIO()
            with redirect_stderr(err):
                data = vbaproject.build_project([("M", source)])
            counts = reported_padding(err.getvalue(), "M")
            self.assertEqual(counts, [(4096 - (25 + length) % 4096)], err.getvalue())
            found, _ = vbaproject.read_project(data)
            code = found[-1].code
            self.assertTrue(code.startswith(source))
            pad = code[len(source):]
            self.assertEqual(len(pad), counts[0])
            self.assertTrue(pad.isascii() and b"\0" not in pad)
            self.assertTrue(code.endswith(b"\r\n") or pad == b" ")
            self.assertIn(pad.replace(b"\r\n", b""), (b"", b" "))
            stream = Raw(data).stream(Raw(data).path("VBA", "M"))
            self.assertEqual(stream[:3], b"\x01\xff\x3f")
            self.assertEqual(len(stream), 4099)
            self.assertEqual(vbaproject.decompress(stream), found[-1].source)
        # The xlsm.py path reports the same padding.
        folder = scratch_folder(self)
        source = printable_crlf(3840, random.Random(4))
        bas = folder / "M.bas"
        bas.write_bytes(b'Attribute VB_Name = "M"\r\n' + source)
        book = folder / "pad.xlsm"
        err = io.StringIO()
        with redirect_stderr(err):
            self.assertEqual(xlsm.main([str(book), "Results", "Data", str(bas)]), 0)
        self.assertEqual(len(reported_padding(err.getvalue(), "M")), 1)
        modules, _ = readbook.Book(book).modules()
        self.assertTrue(modules[-1].code.startswith(source))
        self.assertEqual(len(modules[-1].code) - len(source),
                         reported_padding(err.getvalue(), "M")[0])

    def test_ascii_crlf_sources_round_trip_with_reported_padding(self):
        """Fails when an ASCII/CRLF source of 0 to 9000 bytes is refused or comes
        back as other than the source plus the reported padding. 20000 sources in
        four parts of 5000, each part from its own fixed seed (FUZZ_SEEDS: 20261210
        to 20261213), built in four worker processes. A failing source names its
        part, seed and index and carries its traceback; a worker that dies fails
        the test too. Saw fail first: ValueError 'do not compress'."""
        results = []
        with ProcessPoolExecutor(max_workers=len(FUZZ_SEEDS)) as pool:
            futures = [pool.submit(fuzz_part, seed) for seed in FUZZ_SEEDS]
            for seed, future in zip(FUZZ_SEEDS, futures):
                try:
                    results.append((seed, future.result()))
                except BrokenProcessPool as exc:
                    lost = "the process pool broke, a worker process died first"
                    results.append((seed, (0, None, f"{lost}: {exc}")))
        padded = 0
        for part, (seed, (count, index, failure)) in enumerate(results):
            if failure is not None:
                where = "no source" if index is None else f"source index {index}"
                self.fail(f"part {part} of {len(FUZZ_SEEDS)}, seed {seed}, {where}:\n{failure}")
            padded += count
        self.assertGreater(padded, 0)
        print(f"fuzz: {len(FUZZ_SEEDS) * FUZZ_PER_PART} built, {padded} padded")


# ---------------------------------------------------------------------------
# The package
# ---------------------------------------------------------------------------

class Package(unittest.TestCase):
    def test_parts_and_relationships(self):
        """Fails when the main part is given the .xlsx content type."""
        package = zipfile.ZipFile(io.BytesIO(xlsm.workbook_bytes(["Results", "Data"], TWO)))
        self.assertEqual(package.namelist(), [
            "[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet1.xml",
            "xl/worksheets/sheet2.xml", "xl/styles.xml", "xl/vbaProject.bin"])
        ct = "{http://schemas.openxmlformats.org/package/2006/content-types}"
        types = ElementTree.fromstring(package.read("[Content_Types].xml"))
        defaults = {e.get("Extension"): e.get("ContentType") for e in types.iter(ct + "Default")}
        overrides = {e.get("PartName"): e.get("ContentType")
                     for e in types.iter(ct + "Override")}
        self.assertEqual(defaults["bin"], "application/vnd.ms-office.vbaProject")
        self.assertEqual(overrides["/xl/workbook.xml"],
                         "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
        for name in package.namelist():
            extension = name.rsplit(".", 1)[1]
            self.assertTrue("/" + name in overrides or extension in defaults or
                            name == "[Content_Types].xml", name)
        rel = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
        targets = {r.get("Type").rsplit("/", 1)[1]: r.get("Target") for r in
                   ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels")).iter(rel)}
        self.assertEqual(targets["vbaProject"], "vbaProject.bin")
        top = [r.get("Target") for r in ElementTree.fromstring(package.read("_rels/.rels"))
               .iter(rel)]
        self.assertEqual(top, ["xl/workbook.xml"])

    def test_code_names_match_the_document_modules(self):
        """Fails when the sheets' code names are left out."""
        data = xlsm.workbook_bytes(["Results", "Data"], TWO)
        package = zipfile.ZipFile(io.BytesIO(data))
        main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        book = ElementTree.fromstring(package.read("xl/workbook.xml"))
        names = [book.find(main + "workbookPr").get("codeName")]
        names += [ElementTree.fromstring(package.read(f"xl/worksheets/sheet{i}.xml"))
                  .find(main + "sheetPr").get("codeName") for i in (1, 2)]
        found, _ = vbaproject.read_project(package.read("xl/vbaProject.bin"))
        self.assertEqual(names, [m.name for m in found if m.kind == DOCUMENT])
        self.assertEqual([s.get("name") for s in book.iter(main + "sheet")], ["Results", "Data"])

    def test_bytes_are_fixed(self):
        """Fails when the parts carry the time of writing."""
        data = xlsm.workbook_bytes(["Results", "Data"], TWO)
        self.assertEqual(data, xlsm.workbook_bytes(["Results", "Data"], TWO))
        for info in zipfile.ZipFile(io.BytesIO(data)).infolist():
            self.assertEqual((info.date_time, info.compress_type, info.create_system),
                             ((1980, 1, 1, 0, 0, 0), zipfile.ZIP_STORED, 0))
        self.assertEqual(hashlib.sha256(data).hexdigest(), PINNED)

    def test_sheet_name_refusals(self):
        """Guards sheet-name and sheet-twice."""
        xlsm.workbook_bytes(["A" * 31, "R&D <\"x\">"], [])
        for bad in ["", "A" * 32, "a/b", "a[1]", "'quoted", "tab\there", "History"]:
            with self.assertRaisesRegex(ValueError, "is not 1 to 31"):
                xlsm.workbook_bytes([bad, "Data"], [])
        with self.assertRaisesRegex(ValueError, "used twice"):
            xlsm.workbook_bytes(["Data", "DATA"], [])

    def test_bas_files(self):
        """Guard bas-header; a .bas file goes in and comes out byte for byte."""
        folder = scratch_folder(self)
        good = folder / "tworkbook_good.bas"
        bad = folder / "tworkbook_bad.bas"
        good.write_bytes(b'Attribute VB_Name = "Kit"\r\nOption Explicit\r\n')
        bad.write_bytes(b"Option Explicit\r\n")
        book = folder / "tworkbook.xlsm"
        self.assertEqual(xlsm.main([str(book), "Results", "Data", str(good)]), 0)
        modules, _ = readbook.Book(book).modules()
        self.assertEqual(modules[-1].source, good.read_bytes())
        with self.assertRaisesRegex(ValueError, "first line is not Attribute"):
            xlsm.read_bas(bad)


# ---------------------------------------------------------------------------
# The reader
# ---------------------------------------------------------------------------

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SHARED = f"""<sst xmlns="{MAIN_NS}" count="3" uniqueCount="3">
<si><t>plain</t></si>
<si><r><t>rich </t></r><r><rPr><b/></rPr><t xml:space="preserve">text </t></r>
<rPh sb="0" eb="1"><t>PHONETIC</t></rPh></si>
<si><t>line_x000D__x000A_two _x005F_x0041_</t></si>
</sst>"""
SHEET = f"""<worksheet xmlns="{MAIN_NS}"><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c>
</row>
<row r="2"><c r="A2"><v>0.1</v></c><c r="B2" t="n"><v>3.3333333333333335</v></c>
<c r="C2"><v>-1.7976931348623157E+308</v></c><c r="D2"><v>5E-324</v></c></row>
<row r="3"><c r="A3" t="b"><v>1</v></c><c r="B3" t="b"><v>0</v></c>
<c r="C3" t="e"><v>#N/A</v></c><c r="D3" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>
<row r="4"><c r="A4" t="inlineStr"><is><t>inline</t></is></c>
<c r="B4" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="C4" s="1"/><c r="E4"><v>7</v></c></row>
<row><c><v>1</v></c><c><v>2</v></c></row>
</sheetData></worksheet>"""


class Reader(unittest.TestCase):
    def test_each_cell_kind(self):
        """Fails when shared-string runs are not joined (B1 reads 'rich ')."""
        shared = [readbook.rich_text(si) for si in ElementTree.fromstring(SHARED)]
        cells = readbook.sheet_cells(SHEET, shared)
        self.assertEqual(readbook.rows(cells), [
            ["plain", "rich text ", "line\r\ntwo _x0041_", None, None],
            [0.1, 3.3333333333333335, -1.7976931348623157e308, 5e-324, None],
            [True, False, readbook.CellError("#N/A"), readbook.CellError("#DIV/0!"), None],
            ["inline", "ab", None, None, 7.0],
            [1.0, 2.0, None, None, None]])

    def test_tab_separated_text(self):
        """Fails when numbers print with 15 significant digits."""
        values = [0.1, 3.3333333333333335, 1.0, -0.0, 1e21, True, readbook.CellError("#N/A"),
                  "a\tb\\c\r\n", None]
        self.assertEqual("\t".join(readbook.format_value(v) for v in values),
                         "0.10000000000000001\t3.3333333333333335\t1\t-0\t1e+21\tTRUE\t#N/A\t"
                         "a\\tb\\\\c\\r\\n\t")

    def test_refusals(self):
        """Guards cell-type and cell-ref."""
        with self.assertRaisesRegex(ValueError, "type 'd'"):
            readbook.sheet_cells(f'<worksheet xmlns="{MAIN_NS}"><sheetData><row r="1">'
                                 '<c r="A1" t="d"><v>2026-01-01</v></c></row></sheetData>'
                                 '</worksheet>', [])
        with self.assertRaisesRegex(ValueError, "not a column and a row"):
            readbook.sheet_cells(f'<worksheet xmlns="{MAIN_NS}"><sheetData><row r="1">'
                                 '<c r="R1C1"><v>1</v></c></row></sheetData></worksheet>', [])

    def test_a_package_as_excel_writes_it(self):
        """Fails when relationship targets are not resolved against xl/."""
        data = io.BytesIO()
        rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        with zipfile.ZipFile(data, "w") as package:
            package.writestr("_rels/.rels", xlsm.relationships(
                [(f"{rels}/officeDocument", "xl/workbook.xml")]))
            package.writestr("xl/workbook.xml", xlsm.workbook(["First", "Results"]))
            package.writestr("xl/_rels/workbook.xml.rels", xlsm.relationships([
                (f"{rels}/worksheet", "worksheets/sheet1.xml"),
                (f"{rels}/worksheet", "/xl/worksheets/sheet2.xml"),
                (f"{rels}/sharedStrings", "sharedStrings.xml")]))
            package.writestr("xl/worksheets/sheet1.xml", xlsm.worksheet("Sheet1"))
            package.writestr("xl/worksheets/sheet2.xml", SHEET)
            package.writestr("xl/sharedStrings.xml", SHARED)
        folder = scratch_folder(self)
        path = folder / "tworkbook_read.xlsx"
        path.write_bytes(data.getvalue())
        self.assertEqual(readbook.rows(readbook.Book(path).sheet()), [])
        out = io.StringIO()
        with redirect_stdout(out):
            self.assertEqual(readbook.main([str(path), "Results"]), 0)
        self.assertEqual(out.getvalue().splitlines()[1],
                         "0.10000000000000001\t3.3333333333333335\t"
                         "-1.7976931348623157e+308\t4.9406564584124654e-324\t")
        self.assertEqual(readbook.Book(path).modules(), ([], 1252))
        with self.assertRaisesRegex(ValueError, "no sheet 'Other'"):
            readbook.Book(path).sheet("Other")

    def test_modules_of_a_written_workbook(self):
        """Fails when the attribute lines are printed with the code."""
        folder = scratch_folder(self)
        path = folder / "tworkbook_modules.xlsm"
        path.write_bytes(xlsm.workbook_bytes(["Results", "Data"], TWO))
        out = io.StringIO()
        with redirect_stdout(out):
            self.assertEqual(readbook.main(["--modules", str(path)]), 0)
        self.assertEqual(out.getvalue(), "==== ThisWorkbook\n==== Sheet1\n==== Sheet2\n"
                         "==== Kit\nOption Explicit\r\n' one\r\n==== Rows\n' two\r\n")


if __name__ == "__main__":
    unittest.main()
