#!/usr/bin/env python3
"""Unzip dist/NimProbe-Excel.zip and check its file list and line ends.

Run after ``nim probeKit``. Each check is first run on a planted defect.
"""

import io
import sys
import tempfile
import zipfile
from pathlib import Path

ZIP = Path(__file__).resolve().parents[2] / "dist" / "NimProbe-Excel.zip"
TEXT = ("Probe_Checks.bas", "README.txt")
FILES = ("NimProbe.dll", "NimProbe32.dll", "NimProbeNext.dll") + TEXT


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
            bare = data.replace(b"\r\n", b"")
            # guard: line-ends. The VBA editor imports a file with LF ends wrongly.
            if b"\r\n" not in data or b"\n" in bare or b"\r" in bare:
                found.append(f"{name} does not have CRLF line ends only")
            # guard: ascii. The VBA editor reads the module in the local code page.
            if any(byte > 127 for byte in data):
                found.append(f"{name} is not ASCII")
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


def main():
    failed = []
    for archive, want in (
        (planted(NimProbe32_dot_dll=None), "file list"),
        (planted(Probe_Checks_dot_bas=b"a\n"), "CRLF"),
        (planted(README_dot_txt=b"a\r\nb\n"), "CRLF"),
        (planted(README_dot_txt=b"\xc3\xb6\r\n"), "ASCII"),
    ):
        got = problems(archive)
        if not any(want in problem for problem in got):
            failed.append(f"self-test: did not report '{want}', got {got}")
    if ZIP.is_file():
        failed += problems(ZIP)
    else:
        failed.append(f"{ZIP} is missing; run `nim probeKit`")
    for problem in failed:
        print("FAIL", problem)
    if failed:
        return 1
    print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
