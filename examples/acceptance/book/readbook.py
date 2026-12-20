#!/usr/bin/env python3
"""Read cell values and VBA modules from a workbook Excel saved (.xlsm, .xlsx).

    python3 readbook.py BOOK [SHEET]      print a sheet as tab-separated text
    python3 readbook.py --modules BOOK    print each VBA module's name and code

A sheet is printed from A1 to its last used row and column, one line per row.
Numbers have 17 significant digits, so each prints the exact double Excel
stored; booleans print TRUE or FALSE, error cells their text (``#N/A``), and
text has backslash, tab, CR and LF written as ``\\\\``, ``\\t``, ``\\r``, ``\\n``.
Without SHEET the first sheet is printed.
"""

import posixpath
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from vbaproject import read_project  # noqa: E402

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")
CELL_REF = re.compile(r"([A-Z]{1,3})([0-9]+)")


@dataclass(frozen=True)
class CellError:
    """An error cell, such as ``#N/A`` or ``#DIV/0!``."""
    text: str


def unescape(text):
    """ECMA-376 Part 1, 22.9.2.19 ST_Xstring: ``_xHHHH_`` stands for that
    character, and ``_x005F_`` before such a form keeps it literal."""
    out = []
    at = 0
    while at < len(text):
        match = ESCAPED.match(text, at)
        if match is None:
            out.append(text[at])
            at += 1
        elif match.group(1).upper() == "005F" and ESCAPED.match(text, match.end()):
            out.append(text[match.end():match.end() + 7])
            at = match.end() + 7
        else:
            out.append(chr(int(match.group(1), 16)))
            at = match.end()
    return "".join(out)


def rich_text(element):
    """The text of a shared or inline string: its ``t``, or its runs' ``t``,
    leaving out phonetic runs (``rPh``)."""
    parts = []
    for child in element:
        if child.tag == MAIN + "t":
            parts.append(child.text or "")
        elif child.tag == MAIN + "r":
            parts.extend(t.text or "" for t in child.iter(MAIN + "t"))
    return unescape("".join(parts))


def column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def cell_value(cell, shared):
    """The value of a ``c`` element: float, str, bool, CellError, or None when
    the cell holds no value."""
    kind = cell.get("t", "n")
    value = cell.find(MAIN + "v")
    if kind == "inlineStr":
        inline = cell.find(MAIN + "is")
        return None if inline is None else rich_text(inline)
    if value is None or value.text is None:
        return None
    text = value.text
    if kind == "n":
        return float(text)
    if kind == "s":
        return shared[int(text)]
    if kind == "str":
        return unescape(text)
    if kind == "b":
        return text.strip() == "1"
    if kind == "e":
        return CellError(text)
    # guard: cell-type. A type read as something else would be a wrong value, not an error.
    raise ValueError(f"cell {cell.get('r', '?')} has type {kind!r}, which is not read")


def sheet_cells(xml, shared):
    """``{(row, column): value}`` for the cells of a worksheet's XML that hold a
    value; rows and columns count from 1."""
    root = ElementTree.fromstring(xml)
    cells = {}
    row_number = 0
    for row in root.iter(MAIN + "row"):
        row_number = int(row.get("r", row_number + 1))
        column = 0
        for cell in row.iter(MAIN + "c"):
            ref = cell.get("r")
            if ref is None:
                column += 1
            else:
                match = CELL_REF.fullmatch(ref)
                # guard: cell-ref. A reference read wrongly would move the value.
                if match is None:
                    raise ValueError(f"cell reference {ref!r} is not a column and a row")
                column = column_number(match.group(1))
            value = cell_value(cell, shared)
            if value is not None:
                cells[row_number, column] = value
    return cells


def rows(cells):
    """The cells as rows from A1 to the last used row and column; an empty cell
    is None."""
    if not cells:
        return []
    last_row = max(r for r, _ in cells)
    last_column = max(c for _, c in cells)
    return [[cells.get((r, c)) for c in range(1, last_column + 1)]
            for r in range(1, last_row + 1)]


class Book:
    """A workbook package opened for reading."""

    def __init__(self, path):
        self.zip = zipfile.ZipFile(path)
        main = self._targets("", "_rels/.rels")[f"{REL}/officeDocument"][0]
        self.folder = posixpath.dirname(main)
        rels = posixpath.join(self.folder, "_rels", posixpath.basename(main) + ".rels")
        self.parts = self._targets(self.folder, rels)
        self.by_id = self._ids(self.folder, rels)
        workbook = ElementTree.fromstring(self.zip.read(main))
        self.sheets = [(s.get("name"), self.by_id[s.get(f"{{{REL}}}id")])
                       for s in workbook.iter(MAIN + "sheet")]
        self.shared = []
        for part in self.parts.get(f"{REL}/sharedStrings", []):
            table = ElementTree.fromstring(self.zip.read(part))
            self.shared = [rich_text(si) for si in table.iter(MAIN + "si")]

    def _relations(self, rels):
        if rels not in self.zip.namelist():
            return []
        return ElementTree.fromstring(self.zip.read(rels)).iter(PKG_REL + "Relationship")

    def _target(self, folder, relation):
        target = relation.get("Target")
        if target.startswith("/"):
            return target[1:]
        return posixpath.normpath(posixpath.join(folder, target))

    def _targets(self, folder, rels):
        found = {}
        for relation in self._relations(rels):
            found.setdefault(relation.get("Type"), []).append(self._target(folder, relation))
        return found

    def _ids(self, folder, rels):
        return {r.get("Id"): self._target(folder, r) for r in self._relations(rels)}

    def sheet(self, name=None):
        """The used cells of the sheet called ``name`` (the first sheet if None)."""
        if not self.sheets:
            raise ValueError("the workbook has no sheets")
        found = [part for sheet, part in self.sheets if name is None or sheet == name]
        if not found:
            raise ValueError(f"no sheet {name!r}; the sheets are "
                             f"{', '.join(s for s, _ in self.sheets)}")
        return sheet_cells(self.zip.read(found[0]), self.shared)

    def modules(self):
        """The VBA modules as ``vbaproject.Module`` values, and the code page."""
        part = self.parts.get("http://schemas.microsoft.com/office/2006/relationships/"
                              "vbaProject")
        if not part:
            return [], 1252
        return read_project(self.zip.read(part[0]))


def format_value(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return format(value, ".17g")
    if isinstance(value, CellError):
        return value.text
    return (value.replace("\\", "\\\\").replace("\t", "\\t").replace("\r", "\\r")
            .replace("\n", "\\n"))


def main(argv):
    try:
        if argv[:1] == ["--modules"] and len(argv) == 2:
            modules, code_page = Book(argv[1]).modules()
            for module in modules:
                print(f"==== {module.name}")
                sys.stdout.write(module.code.decode(f"cp{code_page}", "replace"))
            return 0
        if len(argv) in (1, 2) and not argv[0].startswith("--"):
            book = Book(argv[0])
            for row in rows(book.sheet(argv[1] if len(argv) == 2 else None)):
                print("\t".join(format_value(v) for v in row))
            return 0
    except (OSError, KeyError, ValueError, zipfile.BadZipFile,
            ElementTree.ParseError) as error:
        print(f"readbook.py: {error}", file=sys.stderr)
        return 1
    print(__doc__.strip().splitlines()[2].strip(), file=sys.stderr)
    return 2


if __name__ == "__main__":
    # UTF-8 whatever the console's code page: Windows' cp1252 cannot print every cell.
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
