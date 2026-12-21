"""Print a Word host check report and require a PASS for every expected row."""

import argparse
from pathlib import Path
import sys


ROWS = (
    "SelfCheck", "Number", "Text", "List", "Table", "Cell", "WriteBack",
    "Sub", "Default", "Error", "Unload", "Reload",
)


def read(path):
    seen = set()
    ok = True
    with path.open("rb") as source:
        bom = source.read(2)
    encoding = "utf-16" if bom == b"\xff\xfe" else "utf-8-sig"
    with path.open(encoding=encoding) as report:
        header = report.readline().rstrip("\n")
        if header != "Row\tResult\tDetail":
            print("invalid report header", file=sys.stderr)
            ok = False
        print(header)
        for line in report:
            print(line, end="" if line.endswith("\n") else "\n")
            row, _, remainder = line.rstrip("\n").partition("\t")
            status, separator, _ = remainder.partition("\t")
            if not separator or row not in ROWS or row in seen:
                print(f"invalid result row: {row}", file=sys.stderr)
                ok = False
            else:
                seen.add(row)
                if status != "PASS":
                    ok = False
    for row in ROWS:
        if row not in seen:
            print(f"missing row: {row}", file=sys.stderr)
            ok = False
    return 0 if ok else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    args = parser.parse_args()
    try:
        return read(args.file)
    except (OSError, UnicodeError) as error:
        print(error, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
