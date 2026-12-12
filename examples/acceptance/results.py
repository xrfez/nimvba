#!/usr/bin/env python3
"""Print the result table of an acceptance workbook saved after RunAcceptance
(run by ``nim acceptanceRead``).

    python3 -B results.py BOOK [--work]

Reads the workbook's first sheet by position, whatever its name, and prints it
as an aligned table (Row, Result, Detail), numbers with 17 significant digits,
then one summary line counting each result. The first line names the sheets
read. With ``--work`` the second sheet follows. A first sheet whose A1:C1 is
not Row, Result, Detail is an error naming that sheet and what A1:C1 holds.
Exit status 0 when every row reads ``ok`` or ``fact``; 1 when a row reads
anything else (``FAIL``, ``NOT RUN``, ``NO VERDICT``, ``about to run``, or an
unknown or empty result), or when the table has no data rows or the header is
wrong; 2 for a wrong command line.
"""

import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree

sys.path.insert(0, str(Path(__file__).resolve().parent / "book"))
from readbook import Book, format_value, rows, sheet_cells  # noqa: E402

HEADER = ["Row", "Result", "Detail"]
STATUSES = ("ok", "FAIL", "fact", "NOT RUN", "NO VERDICT", "about to run")
PASSING = {"ok", "fact"}


def aligned(lines):
    """``lines`` (lists of texts) as text: every column but the last padded to its widest."""
    widths = {}
    for line in lines:
        for i, text in enumerate(line[:-1]):
            widths[i] = max(widths.get(i, 0), len(text))
    return "".join("  ".join([t.ljust(widths[i]) for i, t in enumerate(line[:-1])] +
                             line[-1:]).rstrip() + "\n" for line in lines)


def texts(sheet_rows, columns=None):
    """The rows' cells as printed texts, cut or filled to ``columns`` cells."""
    return [[format_value(v) for v in (row if columns is None else
                                       (row + [None] * columns)[:columns])]
            for row in sheet_rows]


def summary(statuses):
    """The summary line, and whether every row passed."""
    counts = {status: 0 for status in STATUSES}
    other = 0
    for status in statuses:
        if status in counts:
            counts[status] += 1
        else:
            other += 1
    line = ", ".join(f"{status} {count}" for status, count in counts.items())
    if other:
        line += f", other {other}"
    # guard: passing. Only ok and fact pass; a row that did not finish is no pass.
    passed = bool(statuses) and all(status in PASSING for status in statuses)
    return line, passed


def sheet_by_position(book, index):
    """``(name, cells)`` of the sheet at ``index`` (0 is the first), by position."""
    if index >= len(book.sheets):
        listed = ", ".join(name for name, _ in book.sheets) or "(none)"
        which = "first" if index == 0 else "second"
        raise ValueError(f"no {which} sheet; the sheets are {listed}")
    name, part = book.sheets[index]
    return name, sheet_cells(book.zip.read(part), book.shared)


def a1c1(table):
    """The printed texts of A1:C1, three cells, empty when the sheet has none."""
    row = table[0] if table else []
    return [format_value(v) for v in (list(row) + [None] * 3)[:3]]


def report(book):
    """The table text for ``book``'s first sheet, whether every row passed, and the name."""
    # guard: first-sheet. The table is the first sheet by position, not one named Results.
    name, cells = sheet_by_position(book, 0)
    table = rows(cells)
    held = a1c1(table)
    # guard: header. A1:C1 must be Row, Result, Detail; the error names the sheet and the cells.
    if held != HEADER:
        shown = ", ".join(repr(cell) for cell in held)
        raise ValueError(f"sheet {name!r}: A1:C1 holds {shown}, not Row, Result, Detail")
    body = texts(table[1:], 3)
    out = aligned([HEADER] + body)
    statuses = [line[1] for line in body]
    line, passed = summary(statuses)
    return out + line + "\n", passed, name


def work_report(book):
    """The text to print for ``book``'s second sheet, and that sheet's name."""
    # guard: second-sheet. --work reads the second sheet by position, not one named Work.
    name, cells = sheet_by_position(book, 1)
    work_rows = rows(cells)
    text = "\nWork sheet:\n" + (aligned(texts(work_rows)) if work_rows else "(empty)\n")
    return name, text


def main(argv):
    work = "--work" in argv
    names = [a for a in argv if a != "--work"]
    if len(names) != 1 or names[0].startswith("-"):
        print(__doc__.strip().splitlines()[3].strip(), file=sys.stderr)
        return 2
    path = names[0]
    try:
        book = Book(path)
        out, passed, result_name = report(book)
        read = [result_name]
        work_out = ""
        if work:
            try:
                work_name, work_out = work_report(book)
            except ValueError as error:
                sys.stdout.write("sheets: " + ", ".join(read) + "\n" + out)
                sys.stdout.flush()
                print(f"results.py: {path}: {error}", file=sys.stderr)
                return 1
            read.append(work_name)
        sys.stdout.write("sheets: " + ", ".join(read) + "\n" + out)
        if work:
            sys.stdout.write(work_out)
    except (OSError, KeyError, ValueError, zipfile.BadZipFile,
            ElementTree.ParseError) as error:
        sys.stdout.flush()
        print(f"results.py: {path}: {error}", file=sys.stderr)
        return 1
    return 0 if passed else 1


if __name__ == "__main__":
    # UTF-8 whatever the console's code page: Windows' cp1252 cannot print every cell.
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
