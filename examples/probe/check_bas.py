#!/usr/bin/env python3
"""Check Probe_Checks.bas against NimProbe.dll exports and probe.nim signatures."""

import re
import struct
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BAS = ROOT / "Probe_Checks.bas"
NIM = ROOT / "probe.nim"
DLL = ROOT / "NimProbe.dll"
ABSENT = "probeMissingExport"
MISSING_LIB = "NimProbeMissing.dll"

fails = 0


def fail(msg):
    global fails
    print("FAIL", msg)
    fails += 1


def split_top(text):
    parts = []
    buf = ""
    depth = 0
    for ch in text:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            parts.append(buf.strip())
            buf = ""
        else:
            buf += ch
    if buf.strip():
        parts.append(buf.strip())
    return parts


def nim_exports(text):
    found = {}
    for match in re.finditer(r"exportc:\s*\"(\w+)\"", text):
        name = match.group(1)
        before = text[:match.start()]
        proc = before.rfind("\nproc ")
        if proc < 0:
            proc = before.rfind("proc ")
        sig = before[proc:match.start()]
        params = re.search(r"proc\s+\w+\((.*)\)\s*:", sig, re.S)
        if not params:
            fail(f"could not parse signature for {name}")
            continue
        raw = params.group(1)
        typed = []
        pending = []
        for part in split_top(raw):
            if ":" in part:
                name_part, typ = part.split(":", 1)
                pending.append(name_part.strip())
                for item in pending:
                    typed.append(typ.strip())
                pending = []
            else:
                pending.append(part)
        if pending:
            fail(f"untyped Nim params on {name}: {pending}")
        found[name] = typed
    return found


def expect_vba(nim_type):
    if nim_type == "ptr VARIANT":
        return ("ByRef", "Variant")
    if nim_type == "ptr uint16":
        return ("ByVal", "LongPtr")
    if nim_type == "float64":
        return ("ByVal", "Double")
    if nim_type == "int32":
        return ("ByVal", "Long")
    fail(f"no VBA mapping for Nim type {nim_type}")
    return None


def dll_exports(path):
    data = path.read_bytes()
    pe = struct.unpack_from("<I", data, 0x3C)[0]
    magic = struct.unpack_from("<H", data, pe + 24)[0]
    if magic != 0x20B:
        fail(f"DLL is not PE32+ ({hex(magic)})")
        return set()
    nsect = struct.unpack_from("<H", data, pe + 6)[0]
    opt = struct.unpack_from("<H", data, pe + 20)[0]
    sect = pe + 24 + opt
    sections = []
    for i in range(nsect):
        off = sect + i * 40
        vsize, va, rawsize, raw = struct.unpack_from("<IIII", data, off + 8)
        sections.append((va, max(vsize, rawsize), raw))

    def rva_off(rva):
        for va, size, raw in sections:
            if va <= rva < va + size:
                return raw + (rva - va)
        raise ValueError(hex(rva))

    export_rva = struct.unpack_from("<I", data, pe + 24 + 112)[0]
    eo = rva_off(export_rva)
    nnames = struct.unpack_from("<I", data, eo + 24)[0]
    names_rva = struct.unpack_from("<I", data, eo + 32)[0]
    no = rva_off(names_rva)
    names = set()
    for i in range(nnames):
        nr = struct.unpack_from("<I", data, no + i * 4)[0]
        names.add(data[rva_off(nr):].split(b"\0", 1)[0].decode())
    return names


def vba_declares(text):
    found = []
    for line_no, line in enumerate(text.splitlines(), 1):
        stripped = line.strip()
        if not stripped.lower().startswith("private declare"):
            continue
        if " PtrSafe " not in f" {stripped} ":
            fail(f"line {line_no} Declare is not PtrSafe")
        match = re.match(
            r"Private Declare PtrSafe Function (\w+) Lib \"([^\"]+)\" \((.*)\) As (\w+)",
            stripped,
        )
        if not match:
            fail(f"line {line_no} Declare is not a one-line PtrSafe Function")
            continue
        name, lib, params, ret = match.groups()
        parsed = []
        for part in split_top(params):
            pm = re.match(r"(ByRef|ByVal)\s+(\w+)\s+As\s+(\w+)", part, re.I)
            if not pm:
                fail(f"line {line_no} bad parameter '{part}'")
                continue
            parsed.append((pm.group(1), pm.group(2), pm.group(3)))
        found.append((line_no, name, lib, parsed, ret))
    return found


def main():
    raw = BAS.read_bytes()
    if any(b > 127 for b in raw):
        fail("bas file is not ASCII")
    if b"\r\n" not in raw or raw.replace(b"\r\n", b"").find(b"\n") != -1:
        fail("bas file is not CRLF")
    text = raw.decode("ascii")
    for line_no, line in enumerate(text.splitlines(), 1):
        if len(line) >= 1000:
            fail(f"line {line_no} is {len(line)} characters")
    if "Option Explicit" not in text.splitlines()[:5]:
        fail("Option Explicit is missing")
    if "Public Sub RunProbes(" not in text:
        fail("Public Sub RunProbes is missing")
    if not NIM.is_file() or not DLL.is_file():
        fail("probe.nim or NimProbe.dll is missing; build the DLL first")
        print("FAILED", fails)
        return 1
    signatures = nim_exports(NIM.read_text())
    exports = dll_exports(DLL)
    if ABSENT in exports:
        fail(f"{ABSENT} must stay out of the DLL")
    for name in signatures:
        if name not in exports:
            fail(f"{name} is in probe.nim but not in the DLL")
    declares = vba_declares(text)
    seen = set()
    for line_no, name, lib, params, ret in declares:
        if lib == "kernel32":
            if any(typ != "LongPtr" for _, _, typ in params):
                fail(f"line {line_no} {name} handle or pointer is not LongPtr")
            continue
        if lib == MISSING_LIB:
            continue
        if lib != "NimProbe.dll":
            fail(f"line {line_no} unexpected Lib {lib}")
            continue
        seen.add(name)
        if name == ABSENT:
            if name in exports:
                fail(f"{ABSENT} is exported")
            continue
        if name not in exports:
            fail(f"line {line_no} calls missing export {name}")
            continue
        nim_types = signatures.get(name)
        if nim_types is None:
            fail(f"{name} is exported but has no probe.nim signature")
            continue
        if len(params) != len(nim_types):
            fail(f"{name} has {len(params)} VBA args and {len(nim_types)} Nim args")
            continue
        for (passing, _, typ), nim_type in zip(params, nim_types):
            expected = expect_vba(nim_type)
            if expected and (passing, typ) != expected:
                fail(f"{name} param {passing} {typ} does not match {nim_type}")
    for name in signatures:
        if name not in seen:
            fail(f"bas does not declare {name}")
    if ABSENT not in seen:
        fail(f"bas does not declare {ABSENT}")
    if MISSING_LIB not in text:
        fail("bas does not name the missing DLL")
    if fails:
        print("FAILED", fails)
        return 1
    print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
