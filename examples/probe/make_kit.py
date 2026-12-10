#!/usr/bin/env python3
"""Zip the built probe DLLs, the VBA module and the instructions into dist/.

``nim probeKit`` builds the DLLs and then runs this. ``check_kit.py`` checks the zip,
``check_probe.sh`` calls the DLLs under Wine and ``check_bas.py`` checks the module.
"""

import zipfile
from pathlib import Path

PROBE = Path(__file__).resolve().parent
ZIP = PROBE.parents[1] / "dist" / "NimProbe-Excel.zip"
DLLS = ("NimProbe.dll", "NimProbe32.dll", "NimProbeNext.dll")
TEXT = {"Probe_Checks.bas": "Probe_Checks.bas", "README.txt": "README.md"}


def crlf(path):
    return path.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")


def main():
    ZIP.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(ZIP, "w", zipfile.ZIP_DEFLATED) as zipped:
        for name in DLLS:
            zipped.write(PROBE / name, name)
        for name, source in TEXT.items():
            zipped.writestr(name, crlf(PROBE / source))
    print("wrote", ZIP)


if __name__ == "__main__":
    main()
