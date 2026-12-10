#!/usr/bin/env python3
"""Print the result table of an acceptance workbook saved after RunAcceptance
(run by ``nim acceptanceRead``).

    python3 -B results.py BOOK [--work]

Prints the ``Results`` sheet as an aligned table (Row, Result, Detail), numbers
with 17 significant digits, then one summary line counting each result. With
``--work`` the ``Work`` sheet follows. Exit status 0 when every row reads
``ok`` or ``fact``; 1 when a row reads anything else (``FAIL``, ``NOT RUN``,
``NO VERDICT``, ``about to run``, or an unknown or empty result), or when the
table is empty or missing; 2 for a wrong command line.
"""

import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree

sys.path.insert(0, str(Path(__file__).resolve().parent / "book"))
from readbook import Book, format_value, rows  # noqa: E402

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


def report(book):
    """The text to print for ``book``'s Results sheet, and whether every row passed."""
    table = rows(book.sheet("Results"))
    out = ""
    statuses = []
    if not table:
        out += "The Results sheet is empty: RunAcceptance has not written it.\n"
    elif [format_value(v) for v in table[0][:3]] != HEADER:
        out += "The Results sheet does not start with Row, Result, Detail.\n"
        table = []
    else:
        body = texts(table[1:], 3)
        out += aligned([HEADER] + body)
        statuses = [line[1] for line in body]
    line, passed = summary(statuses)
    return out + line + "\n", passed


def work_report(book):
    """The text to print for ``book``'s Work sheet."""
    work_rows = rows(book.sheet("Work"))
    return "\nWork sheet:\n" + (aligned(texts(work_rows)) if work_rows else "(empty)\n")


def main(argv):
    work = "--work" in argv
    names = [a for a in argv if a != "--work"]
    if len(names) != 1 or names[0].startswith("-"):
        print(__doc__.strip().splitlines()[3].strip(), file=sys.stderr)
        return 2
    try:
        book = Book(names[0])
        out, passed = report(book)
        sys.stdout.write(out)
        if work:
            sys.stdout.write(work_report(book))
    except (OSError, KeyError, ValueError, zipfile.BadZipFile,
            ElementTree.ParseError) as error:
        sys.stdout.flush()
        print(f"results.py: {names[0]}: {error}", file=sys.stderr)
        return 1
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
