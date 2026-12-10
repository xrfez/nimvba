#!/usr/bin/env python3
"""Unzip dist/NimProbe-Excel.zip and check its file list, line ends and module.

Run after ``nim probeKit``. Each check is first run on a planted defect.
``check_bas.py`` and ``vbacheck.py`` both run here. Probe_Checks.bas is pinned
by the SHA-256 of its bytes with line ends normalised to LF.
"""

import hashlib
import io
import struct
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ZIP = Path(__file__).resolve().parents[2] / "dist" / "NimProbe-Excel.zip"
TEXT = ("Probe_Checks.bas", "README.txt")
FILES = ("NimProbe.dll", "NimProbeNext.dll") + TEXT
# SHA-256 of Probe_Checks.bas with line ends normalised to LF.
PROBE_CHECKS_SHA256 = "c23c05ab3136679146297d3333ddd8bb8071fa811a748ec82c07fdaa3afb059b"


def problems(archive):
    found = []
    with tempfile.TemporaryDirectory() as folder, zipfile.ZipFile(archive) as zipped:
        names = sorted(zipped.namelist())
        # guard: file-list. A missing DLL costs the owner's one run.
        if names != sorted(FILES):
            found.append(f"file list is {names}, not {sorted(FILES)}")
        zipped.extractall(folder)
        for name in TEXT:
            path = Path(folder) / name
            if not path.is_file():
                continue
            data = path.read_bytes()
            # guard: zip-digest. The module in the zip is the one that ships, so it is pinned too.
            changed = module_changed(data) if name == "Probe_Checks.bas" else None
            if changed:
                found.append(changed)
            bare = data.replace(b"\r\n", b"")
            # guard: line-ends. The VBA editor imports a file with LF ends wrongly.
            if b"\r\n" not in data or b"\n" in bare or b"\r" in bare:
                found.append(f"{name} does not have CRLF line ends only")
            # guard: ascii. The VBA editor reads the module in the local code page.
            if any(byte > 127 for byte in data):
                found.append(f"{name} is not ASCII")
            if name == "README.txt":
                found.extend(readme_problems(data.decode("ascii", "replace")))
        first = Path(folder) / "NimProbe.dll"
        second = Path(folder) / "NimProbeNext.dll"
        if first.is_file() and second.is_file():
            problem = address_problem(first.read_bytes(), second.read_bytes())
            if problem:
                found.append(problem)
    return found


def ping_rva(data):
    """The RVA of the probePing export, or None when this is not a PE to compare."""
    if not data.startswith(b"MZ"):
        return None
    pe = struct.unpack_from("<I", data, 0x3C)[0]
    if struct.unpack_from("<H", data, pe + 24)[0] != 0x20B:
        raise ValueError("not PE32+")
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
    funcs_rva = struct.unpack_from("<I", data, eo + 28)[0]
    names_rva = struct.unpack_from("<I", data, eo + 32)[0]
    ords_rva = struct.unpack_from("<I", data, eo + 36)[0]
    fo, no, oo = rva_off(funcs_rva), rva_off(names_rva), rva_off(ords_rva)
    for i in range(nnames):
        nr = struct.unpack_from("<I", data, no + i * 4)[0]
        name = data[rva_off(nr):].split(b"\0", 1)[0]
        if name == b"probePing":
            ordinal = struct.unpack_from("<H", data, oo + i * 2)[0]
            return struct.unpack_from("<I", data, fo + ordinal * 4)[0]
    raise ValueError("probePing is not exported")


def address_problem(first, second):
    """None when the two probePing RVAs differ, or this pair is not two PEs."""
    if not first.startswith(b"MZ") or not second.startswith(b"MZ"):
        return None
    try:
        one, two = ping_rva(first), ping_rva(second)
    except (struct.error, ValueError, IndexError) as exc:
        return f"probePing address unreadable ({exc})"
    # guard: ping-address. The same RVA cannot tell a new load from a stale pointer.
    if one == two:
        return f"probePing address {one:#x} is the same in both DLLs"
    return None


def pe_with_ping(rva):
    """A PE32+ just complete enough for ping_rva to read this probePing RVA."""
    blob = bytearray(0x600)
    blob[0:2] = b"MZ"
    struct.pack_into("<I", blob, 0x3C, 0x80)
    struct.pack_into("<I", blob, 0x80, 0x4550)
    struct.pack_into("<H", blob, 0x86, 1)
    struct.pack_into("<H", blob, 0x94, 0xF0)
    struct.pack_into("<H", blob, 0x98, 0x20B)
    struct.pack_into("<I", blob, 0x108, 0x1000)
    struct.pack_into("<IIII", blob, 0x188 + 8, 0x200, 0x1000, 0x200, 0x400)
    struct.pack_into("<III", blob, 0x400 + 20, 1, 1, 0)
    struct.pack_into("<I", blob, 0x400 + 28, 0x1100)
    struct.pack_into("<I", blob, 0x400 + 32, 0x1104)
    struct.pack_into("<I", blob, 0x400 + 36, 0x1108)
    struct.pack_into("<I", blob, 0x500, rva)
    struct.pack_into("<I", blob, 0x504, 0x1110)
    struct.pack_into("<H", blob, 0x508, 0)
    blob[0x510:0x510 + 10] = b"probePing\0"
    return bytes(blob)


README_NEED = (
    "Debug, Compile VBAProject",
    "send its text and the highlighted line, and stop",
    "File, Options, Trust Center, Macro Settings",
    "Break on Unhandled Errors",
    "200000",
    "96",
    "In the Project window on the left, click VBAProject (your .xlsm) first",
    "not into PERSONAL.XLSB",
)
README_FORBID = ("1 GB", "NimProbe32", "32-bit", "inside your OneDrive")


def readme_problems(text):
    """The instructions the owner follows. A wrong step costs the one sitting."""
    found = []
    for phrase in README_NEED:
        # guard: readme-need. The named step has to be in the text the owner reads.
        if phrase not in text:
            found.append(f"README is missing {phrase}")
    for phrase in README_FORBID:
        # guard: readme-old. The cut removed the 32-bit, 1 GB and OneDrive steps.
        if phrase in text:
            found.append(f"README still has {phrase}")
    return found


def planted(**changes):
    """A good archive with entries replaced, or left out when None."""
    entries = {name: b"a\r\n" for name in FILES}
    entries.update({key.replace("_dot_", "."): value for key, value in changes.items()})
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as zipped:
        for name, data in entries.items():
            if data is not None:
                zipped.writestr(name, data)
    return buffer


def status_problem(code, output, label):
    """None when a checker exited 0."""
    # guard: checkers. The kit is not ready when its own module checks fail.
    if code != 0:
        lines = output.strip().splitlines()
        detail = lines[-1] if lines else "no output"
        return f"{label} failed: {detail}"
    return None


def checker_problems():
    found = []
    here = Path(__file__).resolve().parent
    runs = (
        ([sys.executable, str(here / "check_bas.py")], "check_bas.py"),
        ([sys.executable, str(here / "vbacheck.py")], "vbacheck.py"),
    )
    for cmd, label in runs:
        result = subprocess.run(cmd, capture_output=True, text=True)
        problem = status_problem(result.returncode, result.stdout + result.stderr, label)
        if problem:
            found.append(problem)
    return found


def line_ends_lf(data):
    """Bytes with CRLF line ends rewritten as LF, so both checkouts hash alike."""
    return data.replace(b"\r\n", b"\n")


def module_digest(data):
    """SHA-256 hex of module bytes after line ends are normalised to LF."""
    return hashlib.sha256(line_ends_lf(data)).hexdigest()


def digest_failure(got):
    """The one line printed when Probe_Checks.bas is not the reviewed module."""
    return (
        "Probe_Checks.bas changed since it was reviewed "
        f"(expected {PROBE_CHECKS_SHA256}, got {got}): "
        "review the module again, then update the digest"
    )


def module_changed(data):
    """None when data is the reviewed Probe_Checks.bas, else one failure line."""
    got = module_digest(data)
    # guard: module-digest. Any edit of Probe_Checks.bas has to be noticed here.
    if got != PROBE_CHECKS_SHA256:
        return digest_failure(got)
    return None


def digest_self_test(data):
    """A one-character edit is reported; LF and CRLF of the unchanged file pass.

    Broken first by skipping the digest comparison (``if got != PROBE_CHECKS_SHA256``):
    the one-character copy was not reported.
    """
    failed = []
    lf = line_ends_lf(data)
    # One character of a copy: the 'e' of the opening Attribute line.
    changed = lf.replace(b"Attribute", b"Attributf", 1)
    want = digest_failure(module_digest(changed))
    if module_changed(changed) != want:
        failed.append("self-test: did not report a one-character change of Probe_Checks.bas")
    # guard: line-end-cases. Only the reviewed module can pass as LF or CRLF; a changed one
    # gets just the digest line from main, not a line blaming this self-test.
    if module_changed(data) is None:
        if module_changed(lf) is not None:
            failed.append("self-test: LF Probe_Checks.bas did not pass")
        if module_changed(lf.replace(b"\n", b"\r\n")) is not None:
            failed.append("self-test: CRLF Probe_Checks.bas did not pass")
    return failed


def main():
    failed = []
    here = Path(__file__).resolve().parent
    module = (here / "Probe_Checks.bas").read_bytes()
    failed += digest_self_test(module)
    # A copy that is always changed: its LF and CRLF cases must not run, so this adds no line.
    failed += digest_self_test(module.replace(b"Attribute", b"Attributf", 1))
    changed = module_changed(module)
    if changed:
        failed.append(changed)
    for archive, want in (
        (planted(NimProbeNext_dot_dll=None), "file list"),
        (planted(Probe_Checks_dot_bas=b"a\n"), "CRLF"),
        (planted(README_dot_txt=b"a\r\nb\n"), "CRLF"),
        (planted(README_dot_txt=b"\xc3\xb6\r\n"), "ASCII"),
        (planted(NimProbe_dot_dll=pe_with_ping(0xA300),
                 NimProbeNext_dot_dll=pe_with_ping(0xA300)), "probePing address"),
        # The zip is what ships, so its own copy of the module is pinned too.
        (planted(Probe_Checks_dot_bas=module.replace(b"Attribute", b"Attributf", 1)),
         "changed since it was reviewed"),
    ):
        got = problems(archive)
        if not any(want in problem for problem in got):
            failed.append(f"self-test: did not report '{want}', got {got}")
    if status_problem(1, "FAIL boom\n", "vbacheck.py") is None:
        failed.append("self-test: did not report a failed vbacheck.py")
    good_readme = "\n".join(README_NEED) + "\n"
    if not any("missing Debug, Compile VBAProject" in problem
               for problem in readme_problems(good_readme.replace(
                   "Debug, Compile VBAProject", "Debug"))):
        failed.append("self-test: did not report a README missing Compile VBAProject")
    if not any("still has 1 GB" in problem
               for problem in readme_problems(good_readme + "1 GB")):
        failed.append("self-test: did not report a README that still has 1 GB")
    built = address_problem((here / "NimProbe.dll").read_bytes(),
                            (here / "NimProbeNext.dll").read_bytes())
    if built:
        failed.append(built)
    failed += checker_problems()
    failed += readme_problems((here / "README.md").read_text(encoding="ascii"))
    if ZIP.is_file():
        failed += problems(ZIP)
    else:
        failed.append(f"{ZIP} is missing; run `nim probeKit`")
    # guard: one-line. The module in the source and in the zip gives the same line; print it once.
    for problem in dict.fromkeys(failed):
        print("FAIL", problem)
    if failed:
        return 1
    print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
