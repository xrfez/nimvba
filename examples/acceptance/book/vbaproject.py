#!/usr/bin/env python3
"""Write and read the VBA project part of a workbook, ``xl/vbaProject.bin``.

The part is a Compound File (MS-CFB, version 3) holding a VBA project (MS-OVBA)
stored as source only: ``_VBA_PROJECT`` has no performance cache, so Excel
compiles the modules from their source when it opens the workbook.

``build_project(modules, sheet_code_names)`` returns the bytes of the part for
standard modules given as ``(name, source)``; ``read_project(data)`` returns
every module of a part, Excel's own included. ``compress`` and ``decompress``
are the MS-OVBA 2.4.1 algorithm. A module whose last window does not compress
is padded to 4096 bytes and stored raw (``module_stream``); ``compress`` itself
still refuses that window. Python 3 standard library only.
"""

import re
import struct
import sys
from dataclasses import dataclass

# ---------------------------------------------------------------------------
# MS-OVBA 2.4.1: compression
# ---------------------------------------------------------------------------

CHUNK = 4096
# A compressed chunk is at most 4098 bytes: a 2-byte header and 4096 bytes.
MAX_CHUNK = CHUNK + 2


def _bit_count(difference):
    """Bits of a copy token's offset at ``difference`` bytes into its chunk
    (2.4.1.3.19.1): at least 4, else the bits that hold ``difference - 1``."""
    return max((difference - 1).bit_length(), 4)


def _match_length(data, candidate, current, end):
    """How many bytes from ``candidate`` equal those from ``current``, stopping at
    ``end``. The two may overlap, as in the specification's byte-wise loop."""
    limit = end - current
    low, high = 0, 1
    # Grow the probe while it matches, then halve back to the exact length.
    while high <= limit and data[candidate:candidate + high] == data[current:current + high]:
        low, high = high, high * 2
    high = min(high, limit + 1)
    while high - low > 1:
        mid = (low + high) // 2
        if data[candidate:candidate + mid] == data[current:current + mid]:
            low = mid
        else:
            high = mid
    return low


def _compress_chunk(data, start, end):
    """The body of one compressed chunk (2.4.1.3.7) for ``data[start:end]``, or
    None when it does not fit in 4096 bytes.

    A copy token refers back only to a position where an earlier token of the
    chunk starts: the form of the specification's worked examples (MS-OVBA 3.2),
    which this reproduces byte for byte. Any earlier position is allowed by the
    decompression algorithm, so the choice changes only which bytes are written.
    """
    out = bytearray()
    # Where each earlier token of this chunk starts, by its first 3 bytes, nearest
    # last. A copy token needs at least 3 equal bytes, so no other candidate wins.
    starts = {}
    current = start
    while current < end:
        flag_at = len(out)
        out.append(0)
        flags = 0
        for index in range(8):
            if current >= end:
                break
            best_length = 0
            best = 0
            key = data[current:current + 3]
            if current + 3 <= end:
                # Matching (2.4.1.3.19.4): the longest match, the nearest among equals.
                for candidate in reversed(starts.get(key, ())):
                    length = _match_length(data, candidate, current, end)
                    if length > best_length:
                        best_length, best = length, candidate
                starts.setdefault(key, []).append(current)
            if best_length >= 3:
                bits = _bit_count(current - start)
                length = min(best_length, (0xFFFF >> bits) + 3)
                token = ((current - best - 1) << (16 - bits)) | (length - 3)
                out += struct.pack("<H", token)
                flags |= 1 << index
                current += length
            else:
                out.append(data[current])
                current += 1
            if len(out) > CHUNK:
                return None
        out[flag_at] = flags
    return out


def compress(data):
    """MS-OVBA 2.4.1.3.6: ``data`` as a CompressedContainer.

    A full 4096-byte block that does not compress is stored raw, as 2.4.1.3.7
    does. A shorter last block that does not compress raises ``ValueError``: the
    raw form always holds 4096 bytes, so 2.4.1.3.10 pads it with zeros, and the
    zeros would be read back as part of the text. This function cannot pad
    arbitrary bytes. Module text is padded by ``module_stream`` instead, so a
    valid source never reaches the refusal.
    """
    data = bytes(data)
    out = bytearray(b"\x01")
    for start in range(0, len(data), CHUNK):
        end = min(start + CHUNK, len(data))
        body = _compress_chunk(data, start, end)
        if body is not None:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3))
            out += body
        # guard: short-raw. A raw block shorter than 4096 bytes is read back padded.
        elif end - start < CHUNK:
            raise ValueError(f"bytes {start} to {end} do not compress, and a raw block "
                             "would add zero bytes to the text")
        else:
            out += struct.pack("<H", 0x3FFF)
            out += data[start:end]
    return bytes(out)


def decompress(data):
    """MS-OVBA 2.4.1.3.1: the bytes of a CompressedContainer. Raises
    ``ValueError`` on a container the specification does not allow."""
    # guard: container-signature. A container starts with 0x01 (2.4.1.1.1).
    if len(data) < 1 or data[0] != 0x01:
        raise ValueError("compressed container does not start with 0x01")
    out = bytearray()
    at = 1
    while at < len(data):
        if at + 2 > len(data):
            raise ValueError(f"chunk header cut off at byte {at}")
        header = struct.unpack_from("<H", data, at)[0]
        # guard: chunk-signature. Bits 12 to 14 of a chunk header are 0b011 (2.4.1.1.5).
        if (header >> 12) & 0x7 != 0x3:
            raise ValueError(f"chunk at byte {at} has signature {(header >> 12) & 0x7}, not 3")
        end = min(at + (header & 0x0FFF) + 3, len(data))
        chunk_start = len(out)
        at += 2
        if header & 0x8000 == 0:
            if at + CHUNK > len(data):
                raise ValueError(f"raw chunk at byte {at - 2} holds fewer than 4096 bytes")
            out += data[at:at + CHUNK]
            at += CHUNK
            continue
        while at < end:
            flags = data[at]
            at += 1
            for index in range(8):
                if at >= end:
                    break
                if flags & (1 << index) == 0:
                    out.append(data[at])
                    at += 1
                    continue
                if at + 2 > end:
                    raise ValueError(f"copy token cut off at byte {at}")
                token = struct.unpack_from("<H", data, at)[0]
                at += 2
                difference = len(out) - chunk_start
                bits = _bit_count(difference)
                length = (token & (0xFFFF >> bits)) + 3
                offset = (token >> (16 - bits)) + 1
                # guard: copy-offset. A copy token reaches back only into its own chunk.
                if offset > difference:
                    raise ValueError(f"copy token at byte {at - 2} reaches {offset} bytes "
                                     f"back, {difference} are in its chunk")
                source = len(out) - offset
                for i in range(length):
                    out.append(out[source + i])
    return bytes(out)


# ---------------------------------------------------------------------------
# MS-CFB: the compound file
# ---------------------------------------------------------------------------

SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
SECTOR = 512
MINI_SECTOR = 64
MINI_CUTOFF = 4096
DIFSECT = 0xFFFFFFFC
FATSECT = 0xFFFFFFFD
ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
NOSTREAM = 0xFFFFFFFF
STORAGE, STREAM, ROOT = 1, 2, 5
RED, BLACK = 0, 1
HEADER_DIFAT = 109


@dataclass
class Stream:
    name: str
    data: bytes


@dataclass
class Storage:
    name: str
    children: list


def name_key(name):
    """MS-CFB 2.6.4: shorter names sort first, equal lengths by upper case."""
    return (len(name), name.upper())


def _tree(children, first_id):
    """Directory ids and a red-black tree (MS-CFB 2.6.4) for ``children``.

    Returns ``(root id, {id: (left, right, color)})`` with ids from
    ``first_id`` in sorted order. The tree is built by halving the sorted list,
    so every level but the deepest is full; when the deepest is not full its
    nodes are red, all others black. Every path then passes the same number of
    black nodes and no red node has a red child.
    """
    count = len(children)
    links = {}
    depths = {}

    def build(low, high, depth):
        if low >= high:
            return NOSTREAM
        mid = (low + high) // 2
        left = build(low, mid, depth + 1)
        right = build(mid + 1, high, depth + 1)
        links[first_id + mid] = [left, right, BLACK]
        depths[first_id + mid] = depth
        return first_id + mid

    root = build(0, count, 0)
    deepest = max(depths.values(), default=0)
    if count != (1 << (deepest + 1)) - 1:
        for node, depth in depths.items():
            if depth == deepest:
                links[node][2] = RED
    return root, links


def _chain(fat, first, count):
    """Mark ``count`` consecutive sectors from ``first`` as one chain."""
    for i in range(count):
        fat[first + i] = first + i + 1 if i + 1 < count else ENDOFCHAIN


def _entry(name, kind, color, left, right, child, start, size):
    encoded = (name + "\0").encode("utf-16-le") if name else b""
    return struct.pack("<64sHBBIII16sIQQIQ", encoded, len(encoded), kind, color, left,
                       right, child, bytes(16), 0, 0, 0, start, size)


def build_cfb(root_children):
    """A version 3 compound file holding ``root_children`` (Stream and Storage).

    Streams under 4096 bytes go to the mini stream (MS-CFB 2.6.3). The sectors
    are laid out as: FAT, directory, mini FAT, mini stream, then each larger
    stream. All times and class ids are zero.
    """
    entries = []  # (name, kind, node)

    def flatten(children):
        ordered = sorted(children, key=lambda node: name_key(node.name))
        first = len(entries)
        for node in ordered:
            entries.append([node.name, STREAM if isinstance(node, Stream) else STORAGE, node])
        root, links = _tree(ordered, first)
        for index, node in enumerate(ordered):
            entry = entries[first + index]
            entry.extend(links[first + index])
            entry.append(flatten(node.children) if isinstance(node, Storage) else NOSTREAM)
        return root

    entries.append(["Root Entry", ROOT, None, NOSTREAM, NOSTREAM, BLACK])
    entries[0].append(flatten(root_children))

    small = [e for e in entries if e[1] == STREAM and len(e[2].data) < MINI_CUTOFF]
    large = [e for e in entries if e[1] == STREAM and len(e[2].data) >= MINI_CUTOFF]
    for entry in small + large:
        if not entry[2].data:
            raise ValueError(f"stream {entry[0]} is empty")
    mini = bytearray()
    minifat = []
    for entry in small:
        first = len(minifat)
        sectors = -(-len(entry[2].data) // MINI_SECTOR)
        minifat.extend([0] * sectors)
        _chain(minifat, first, sectors)
        mini += entry[2].data.ljust(sectors * MINI_SECTOR, b"\0")
        entry.append((first, len(entry[2].data)))

    def sectors_of(size):
        return -(-size // SECTOR)

    dir_sectors = sectors_of(len(entries) * 128)
    minifat_sectors = sectors_of(len(minifat) * 4)
    mini_sectors = sectors_of(len(mini))
    data_sectors = dir_sectors + minifat_sectors + mini_sectors + sum(
        sectors_of(len(e[2].data)) for e in large)
    fat_sectors = 1
    while fat_sectors * (SECTOR // 4) < fat_sectors + data_sectors:
        fat_sectors += 1
    # guard: difat. Only the header's 109 FAT locations are written, about 7 MB of file.
    if fat_sectors > HEADER_DIFAT:
        raise ValueError(f"the project needs {fat_sectors} FAT sectors; at most "
                         f"{HEADER_DIFAT} are supported")
    fat = [FREESECT] * (fat_sectors * (SECTOR // 4))
    for i in range(fat_sectors):
        fat[i] = FATSECT
    next_sector = fat_sectors

    def place(count):
        nonlocal next_sector
        first = next_sector if count else ENDOFCHAIN
        _chain(fat, next_sector, count)
        next_sector += count
        return first

    dir_start = place(dir_sectors)
    minifat_start = place(minifat_sectors)
    mini_start = place(mini_sectors)
    body = bytearray()
    for entry in large:
        entry.append((place(sectors_of(len(entry[2].data))), len(entry[2].data)))
        body += entry[2].data.ljust(sectors_of(len(entry[2].data)) * SECTOR, b"\0")

    directory = bytearray()
    for name, kind, node, left, right, color, child, *location in entries:
        if kind == ROOT:
            start, size = mini_start, len(mini)
        elif kind == STORAGE:
            start, size = 0, 0
        else:
            start, size = location[0]
        directory += _entry(name, kind, color, left, right, child, start, size)
    while len(directory) % SECTOR:
        directory += _entry("", 0, RED, NOSTREAM, NOSTREAM, NOSTREAM, 0, 0)

    minifat_bytes = struct.pack(f"<{len(minifat)}I", *minifat)
    minifat_bytes += b"\xff" * (minifat_sectors * SECTOR - len(minifat_bytes))
    difat = list(range(fat_sectors)) + [FREESECT] * (HEADER_DIFAT - fat_sectors)
    header = SIGNATURE + bytes(16) + struct.pack(
        "<HHHHH6sIIIIIIIII", 0x003E, 0x0003, 0xFFFE, 9, 6, bytes(6), 0, fat_sectors,
        dir_start, 0, MINI_CUTOFF, minifat_start, minifat_sectors, ENDOFCHAIN, 0)
    header += struct.pack(f"<{HEADER_DIFAT}I", *difat)
    return b"".join([header, struct.pack(f"<{len(fat)}I", *fat), directory, minifat_bytes,
                     bytes(mini).ljust(mini_sectors * SECTOR, b"\0"), body])


@dataclass
class Entry:
    """One directory entry of a compound file as read."""
    id: int
    name: str
    kind: int
    color: int
    left: int
    right: int
    child: int
    start: int
    size: int


class CompoundFile:
    """A compound file read into memory (MS-CFB, versions 3 and 4)."""

    def __init__(self, data):
        # guard: cfb-signature. Anything else is not a compound file (MS-CFB 2.2).
        if len(data) < 512 or data[:8] != SIGNATURE:
            raise ValueError("not a compound file: the signature is missing")
        self.data = data
        (self.minor, self.major, _, shift, mini_shift, _, _, self.fat_count, dir_start, _,
         self.mini_cutoff, minifat_start, _, difat_start, difat_count) = struct.unpack_from(
             "<HHHHH6sIIIIIIIII", data, 24)
        self.sector = 1 << shift
        self.mini_sector = 1 << mini_shift
        difat = list(struct.unpack_from(f"<{HEADER_DIFAT}I", data, 76))
        per_sector = self.sector // 4
        for sector in self._walk(difat_start, lambda s: struct.unpack_from(
                "<I", self._sector(s), self.sector - 4)[0], difat_count):
            difat.extend(struct.unpack_from(f"<{per_sector - 1}I", self._sector(sector)))
        self.fat = []
        for sector in difat[:self.fat_count]:
            self.fat.extend(struct.unpack(f"<{per_sector}I", self._sector(sector)))
        raw = self._read_chain(dir_start)
        self.entries = []
        for index in range(len(raw) // 128):
            (name, length, kind, color, left, right, child, _, _, _, _, start,
             size) = struct.unpack_from("<64sHBBIII16sIQQIQ", raw, index * 128)
            text = name[:max(length - 2, 0)].decode("utf-16-le")
            if self.major == 3:
                size &= 0xFFFFFFFF
            self.entries.append(Entry(index, text, kind, color, left, right, child, start,
                                      size))
        root = self.entries[0]
        self.mini_stream = self._read_chain(root.start)[:root.size]
        self.minifat = list(self._ints(self._read_chain(minifat_start)))

    @staticmethod
    def _ints(data):
        return struct.unpack(f"<{len(data) // 4}I", data[:len(data) // 4 * 4])

    def _sector(self, number):
        at = (number + 1) * self.sector
        if at + self.sector > len(self.data):
            raise ValueError(f"sector {number} lies past the end of the file")
        return self.data[at:at + self.sector]

    def _walk(self, first, following, limit):
        """The sector numbers of a chain; a loop or a number out of range raises."""
        found = []
        sector = first
        while sector != ENDOFCHAIN and sector != FREESECT:
            # guard: chain. A chain that loops or leaves the table never ends.
            if len(found) >= limit:
                raise ValueError(f"sector chain from {first} is longer than {limit} sectors")
            found.append(sector)
            sector = following(sector)
        return found

    def chain(self, first):
        """The sector numbers of the FAT chain that starts at ``first``."""
        def following(sector):
            if sector >= len(self.fat):
                raise ValueError(f"sector {sector} is not in the FAT")
            return self.fat[sector]
        return self._walk(first, following, len(self.fat))

    def mini_chain(self, first):
        """The mini sector numbers of the mini FAT chain that starts at ``first``."""
        def following(sector):
            if sector >= len(self.minifat):
                raise ValueError(f"mini sector {sector} is not in the mini FAT")
            return self.minifat[sector]
        return self._walk(first, following, len(self.minifat))

    def _read_chain(self, first):
        return b"".join(self._sector(s) for s in self.chain(first))

    def stream(self, entry):
        """The bytes of a stream entry."""
        if entry.size < self.mini_cutoff:
            size = self.mini_sector
            data = b"".join(self.mini_stream[s * size:(s + 1) * size]
                            for s in self.mini_chain(entry.start))
        else:
            data = self._read_chain(entry.start)
        if len(data) < entry.size:
            raise ValueError(f"stream {entry.name} holds {len(data)} of {entry.size} bytes")
        return data[:entry.size]

    def children(self, entry):
        """The entries of a storage in tree order (smallest name first)."""
        found = []
        stack = []
        node = entry.child
        while stack or node != NOSTREAM:
            while node != NOSTREAM:
                if len(stack) + len(found) > len(self.entries):
                    raise ValueError(f"directory tree under {entry.name} loops")
                stack.append(node)
                node = self.entries[node].left
            node = stack.pop()
            found.append(self.entries[node])
            node = self.entries[node].right
        return found

    def find(self, path):
        """The entry at a ``/``-separated path from the root, or None."""
        entry = self.entries[0]
        for part in path.split("/"):
            match = [e for e in self.children(entry) if e.name.upper() == part.upper()]
            if not match:
                return None
            entry = match[0]
        return entry


# ---------------------------------------------------------------------------
# MS-OVBA 2.3: the project
# ---------------------------------------------------------------------------

CODE_PAGE = 1252
PROJECT_NAME = "VBAProject"
# ProjectId (2.3.1.2): any GUID; this one is fixed so the part is the same every time.
PROJECT_ID = "{4E494D56-4241-4B49-5400-000000000001}"
STANDARD, DOCUMENT = 0x0021, 0x0022
WORKBOOK_BASE = "0{00020819-0000-0000-C000-000000000046}"
WORKSHEET_BASE = "0{00020820-0000-0000-C000-000000000046}"
IDENTIFIER = re.compile(r"[A-Za-z][A-Za-z0-9_]{0,30}")
# Streams the project writes itself. A module of the same name is a second stream.
PROJECT_STREAMS = {"DIR", "_VBA_PROJECT", "PROJECT", "PROJECTWM"}


def document_header(name, base):
    """The attribute lines Excel stores at the top of a document module."""
    return "".join(line + "\r\n" for line in (
        f'Attribute VB_Name = "{name}"',
        f'Attribute VB_Base = "{base}"',
        "Attribute VB_GlobalNameSpace = False",
        "Attribute VB_Creatable = False",
        "Attribute VB_PredeclaredId = True",
        "Attribute VB_Exposed = True",
        "Attribute VB_TemplateDerived = False",
        "Attribute VB_Customizable = True")).encode("ascii")


def check_source(name, source):
    """Raise ``ValueError`` unless ``source`` is ASCII lines each ending in CRLF.
    The message names the module and the 1-based line."""
    data = source.encode("utf-8") if isinstance(source, str) else bytes(source)
    lines = data.split(b"\r\n")
    for number, text in enumerate(lines, 1):
        for byte in text:
            # guard: ascii. The source is read in the project's code page, 1252.
            if byte > 127:
                raise ValueError(f"module {name}, line {number}: byte 0x{byte:02X} is not ASCII")
        # guard: line-ends. A CR or LF outside a CRLF pair, or a last line without one,
        # is not a VBA line end.
        if b"\r" in text or b"\n" in text or (number == len(lines) and text):
            raise ValueError(f"module {name}, line {number}: lines end in CRLF, and only there")
        # guard: attribute. The writer writes the module's attribute line itself.
        if number == 1 and text.lower().startswith(b"attribute "):
            raise ValueError(f"module {name}, line 1: an Attribute line; give the code "
                             "without the module's attribute header")
    return data


def _record(ident, payload):
    return struct.pack("<HI", ident, len(payload)) + payload


def _text_record(ident, text, unicode_ident):
    """A record of MBCS text followed by its Reserved id and UTF-16 copy."""
    return (_record(ident, text.encode("cp1252")) +
            struct.pack("<HI", unicode_ident, len(text) * 2) + text.encode("utf-16-le"))


def dir_stream(modules):
    """The decompressed ``dir`` stream (2.3.4.2) for ``(name, type)`` pairs."""
    out = bytearray()
    out += _record(0x0001, struct.pack("<I", 3))  # PROJECTSYSKIND: 64-bit Windows
    out += _record(0x0002, struct.pack("<I", 0x0409))  # PROJECTLCID
    out += _record(0x0014, struct.pack("<I", 0x0409))  # PROJECTLCIDINVOKE
    out += _record(0x0003, struct.pack("<H", CODE_PAGE))  # PROJECTCODEPAGE
    out += _record(0x0004, PROJECT_NAME.encode("cp1252"))  # PROJECTNAME
    out += _text_record(0x0005, "", 0x0040)  # PROJECTDOCSTRING
    out += _text_record(0x0006, "", 0x003D)  # PROJECTHELPFILEPATH (two copies)
    out += _record(0x0007, struct.pack("<I", 0))  # PROJECTHELPCONTEXT
    out += _record(0x0008, struct.pack("<I", 0))  # PROJECTLIBFLAGS
    # PROJECTVERSION: its Reserved field is 4 although 6 bytes follow.
    out += struct.pack("<HIIH", 0x0009, 4, 1, 0)
    out += _text_record(0x000C, "", 0x003C)  # PROJECTCONSTANTS
    # No PROJECTREFERENCES: Excel's own libraries are the host's, never listed.
    out += _record(0x000F, struct.pack("<H", len(modules)))  # PROJECTMODULES count
    out += _record(0x0013, struct.pack("<H", 0xFFFF))  # PROJECTCOOKIE
    for name, kind in modules:
        out += _record(0x0019, name.encode("cp1252"))  # MODULENAME
        out += _record(0x0047, name.encode("utf-16-le"))  # MODULENAMEUNICODE
        out += _text_record(0x001A, name, 0x0032)  # MODULESTREAMNAME
        out += _text_record(0x001C, "", 0x0048)  # MODULEDOCSTRING
        out += _record(0x0031, struct.pack("<I", 0))  # MODULEOFFSET: source at 0
        out += _record(0x001E, struct.pack("<I", 0))  # MODULEHELPCONTEXT
        out += _record(0x002C, struct.pack("<H", 0xFFFF))  # MODULECOOKIE
        out += _record(kind, b"")  # MODULETYPE
        out += _record(0x002B, b"")  # MODULE Terminator
    out += _record(0x0010, b"")  # dir Terminator
    return bytes(out)


def encrypt(data, seed=0):
    """MS-OVBA 2.4.3.2 Data Encryption of ``data`` as upper-case hex."""
    key = sum(PROJECT_ID.encode("cp1252")) & 0xFF
    version = 2
    out = [seed, seed ^ version, seed ^ key]
    plain = [seed] * ((seed & 6) // 2) + list(struct.pack("<I", len(data))) + list(data)
    unencrypted = key
    for byte in plain:
        out.append(byte ^ ((out[-2] + unencrypted) & 0xFF))
        unencrypted = byte
    return bytes(out).hex().upper()


def decrypt(text):
    """MS-OVBA 2.4.3.3: the data of an encrypted hex string."""
    raw = bytes.fromhex(text)
    seed, version_enc, key_enc = raw[0], raw[1], raw[2]
    if seed ^ version_enc != 2:
        raise ValueError(f"encrypted value {text} has version {seed ^ version_enc}, not 2")
    unencrypted = seed ^ key_enc
    previous = [version_enc, key_enc]
    plain = []
    for byte in raw[3:]:
        value = byte ^ ((previous[-2] + unencrypted) & 0xFF)
        plain.append(value)
        previous.append(byte)
        unencrypted = value
    plain = plain[(seed & 6) // 2:]
    length = struct.unpack("<I", bytes(plain[:4]))[0]
    if length != len(plain) - 4:
        raise ValueError(f"encrypted value {text} says {length} bytes, holds {len(plain) - 4}")
    return bytes(plain[4:])


def project_stream(modules):
    """The ``PROJECT`` stream (2.3.1): its required properties and Excel's host
    extender line, nothing else."""
    lines = [f'ID="{PROJECT_ID}"']
    for name, kind in modules:
        lines.append(f"Document={name}/&H00000000" if kind == DOCUMENT else f"Module={name}")
    lines += [
        f'Name="{PROJECT_NAME}"',
        'HelpContextID="0"',
        f'CMG="{encrypt(bytes(4))}"',  # ProjectProtectionState: not protected
        f'DPB="{encrypt(bytes(1))}"',  # ProjectPassword: none
        f'GC="{encrypt(bytes([0xFF]))}"',  # ProjectVisibilityState: visible
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
    ]
    return "".join(line + "\r\n" for line in lines).encode("cp1252")


def projectwm_stream(modules):
    """The ``PROJECTwm`` stream (2.3.3): each name in MBCS and UTF-16, then 0x0000."""
    out = bytearray()
    for name, _ in modules:
        out += name.encode("cp1252") + b"\0" + name.encode("utf-16-le") + b"\0\0"
    return bytes(out + b"\0\0")


# _VBA_PROJECT (2.3.4.1): Reserved1 0x61CC, Version 0xFFFF, Reserved2 0x00 and
# Reserved3; no PerformanceCache, so the project is compiled from source.
VBA_PROJECT = bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00])


def _chunk_padding(short):
    """Trailing bytes that lengthen a window of ``short`` bytes (1 to 4095) to 4096.

    Even counts are CRLF. An odd count puts one space before a CRLF. A count of
    1 is a single space: a CRLF-ended suffix of one byte does not exist, and the
    window must still be exactly 4096 bytes.
    """
    extra = CHUNK - short
    if extra % 2 == 1:
        return b" " + b"\r\n" * ((extra - 1) // 2)
    return b"\r\n" * (extra // 2)


def module_stream(text):
    """The compressed stream of a module's ``text``, and how many bytes were added.

    When the final window is shorter than 4096 bytes and does not fit one
    compressed chunk, the text is padded (``_chunk_padding``) until that window
    is exactly 4096 bytes, and the window is stored raw. ``compress`` still
    refuses a short incompressible window; only text may grow by blank lines.
    """
    text = bytes(text)
    start = (len(text) // CHUNK) * CHUNK
    # guard: pad-window. A short final window that does not compress is padded.
    if start < len(text) and _compress_chunk(text, start, len(text)) is None:
        pad = _chunk_padding(len(text) - start)
        text += pad
        window = text[start:start + CHUNK]
        return compress(text[:start]) + struct.pack("<H", 0x3FFF) + window, len(pad)
    return compress(text), 0


def build_project(modules, sheet_code_names=("Sheet1", "Sheet2")):
    """The bytes of ``vbaProject.bin`` for standard ``modules`` as ``(name, source)``.

    ``source`` is the code of the module without its ``Attribute VB_Name`` line,
    ASCII with CRLF line ends (str or bytes); the writer adds the attribute
    line. The project also holds the document modules ``ThisWorkbook`` and one
    per sheet code name. A final window that does not compress is padded to
    4096 bytes and stored raw; stderr says which module got how many bytes.
    A name of a project stream (``dir``, ``_VBA_PROJECT``, ``PROJECT``,
    ``PROJECTwm``, or any ``__SRP_`` name, ignoring case) is refused. Raises
    ``ValueError`` naming the module (and line) of a source or name it cannot
    store.
    """
    documents = [("ThisWorkbook", WORKBOOK_BASE)] + [(n, WORKSHEET_BASE)
                                                       for n in sheet_code_names]
    stored = []
    seen = set()
    for name, header, kind in [(n, document_header(n, b), DOCUMENT) for n, b in documents] + [
            (n, None, STANDARD) for n, _ in modules]:
        # guard: stream-name. A module of this name is a second stream of the
        # project's own (dir, _VBA_PROJECT, PROJECT, PROJECTwm, or __SRP_*).
        if name.upper() in PROJECT_STREAMS or name.upper().startswith("__SRP_"):
            raise ValueError(f"module name {name} is a project stream")
        # guard: name. A VBA module name is an identifier of at most 31 characters.
        if not IDENTIFIER.fullmatch(name):
            raise ValueError(f"module name {name!r} is not a letter followed by at most 30 "
                             "letters, digits or underscores")
        # guard: duplicate. VBA names ignore case, and each module needs its own stream.
        if name.upper() in seen:
            raise ValueError(f"module name {name} is used twice")
        seen.add(name.upper())
        stored.append((name, header, kind))
    sources = dict(modules)
    listed = [(name, kind) for name, _, kind in stored]
    # PROJECT, PROJECTwm and _VBA_PROJECT are not compressed, so they never hit
    # the short-window refusal. dir is repeated record ids and UTF-16 zeros:
    # every window compresses (name lengths 1 to 31 with a short last window
    # stayed under half of 4096). A document module is under 400 bytes, below
    # the 3641-byte floor of that refusal. Only a caller's module text can reach
    # it, and module_stream pads that text.
    streams = [Stream("dir", compress(dir_stream(listed))),
               Stream("_VBA_PROJECT", VBA_PROJECT)]
    for name, header, kind in stored:
        if header is None:
            header = f'Attribute VB_Name = "{name}"\r\n'.encode("ascii")
            text = header + check_source(name, sources[name])
        else:
            text = header
        try:
            packed, padded = module_stream(text)
        except ValueError as error:
            raise ValueError(f"module {name}: {error}") from None
        if padded:
            print(f"module {name}: padded {padded} bytes", file=sys.stderr)
        streams.append(Stream(name, packed))
    return build_cfb([Stream("PROJECT", project_stream(listed)),
                      Stream("PROJECTwm", projectwm_stream(listed)),
                      Storage("VBA", streams)])


# ---------------------------------------------------------------------------
# Reading a project
# ---------------------------------------------------------------------------

@dataclass
class Record:
    """One record of a decompressed ``dir`` stream."""
    id: int
    size: int
    data: bytes


def dir_records(data):
    """Split a decompressed ``dir`` stream into records in file order.

    Every record is an id, a 4-byte size and that many bytes, except
    PROJECTVERSION (0x0009), whose size field is 4 but which holds 6 bytes.
    The Reserved ids inside text records (0x0040, 0x003D, 0x003C, 0x0032,
    0x0048, 0x003E) come out as records of their own.
    """
    records = []
    at = 0
    while at < len(data):
        if at + 6 > len(data):
            raise ValueError(f"dir record cut off at byte {at}")
        ident, size = struct.unpack_from("<HI", data, at)
        length = 6 if ident == 0x0009 else size
        if at + 6 + length > len(data):
            raise ValueError(f"dir record 0x{ident:04X} at byte {at} runs past the end")
        records.append(Record(ident, size, data[at + 6:at + 6 + length]))
        at += 6 + length
    return records


@dataclass
class Module:
    """A module as read from a project: its source is the stored text, attribute
    lines included, in the project's code page."""
    name: str
    stream: str
    kind: int
    offset: int
    source: bytes

    @property
    def code(self):
        """The source without its leading ``Attribute VB_`` lines."""
        lines = self.source.split(b"\r\n")
        at = 0
        while at < len(lines) - 1 and lines[at].startswith(b"Attribute VB_"):
            at += 1
        return b"\r\n".join(lines[at:])


def read_project(data):
    """The modules of a ``vbaProject.bin``, in the order of its ``dir`` stream,
    and the project's code page."""
    cfb = CompoundFile(data)
    entry = cfb.find("VBA/dir")
    if entry is None:
        raise ValueError("the project has no VBA/dir stream")
    code_page = CODE_PAGE
    modules = []
    current = None
    for record in dir_records(decompress(cfb.stream(entry))):
        if record.id == 0x0003:
            code_page = struct.unpack("<H", record.data)[0]
        elif record.id == 0x0019:
            current = Module(record.data.decode(f"cp{code_page}"), "", STANDARD, 0, b"")
        elif current is None:
            pass
        elif record.id == 0x0047:
            current.name = record.data.decode("utf-16-le")
        elif record.id == 0x001A:
            current.stream = record.data.decode(f"cp{code_page}")
        elif record.id == 0x0032:
            current.stream = record.data.decode("utf-16-le")
        elif record.id == 0x0031:
            current.offset = struct.unpack("<I", record.data)[0]
        elif record.id in (STANDARD, DOCUMENT):
            current.kind = record.id
        elif record.id == 0x002B:
            stream = cfb.find("VBA/" + current.stream)
            if stream is None:
                raise ValueError(f"module {current.name} has no stream {current.stream}")
            current.source = decompress(cfb.stream(stream)[current.offset:])
            modules.append(current)
            current = None
    return modules, code_page
