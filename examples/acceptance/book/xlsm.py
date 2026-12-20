#!/usr/bin/env python3
"""Write a macro-enabled workbook (.xlsm) with VBA modules inside.

    python3 xlsm.py OUTPUT.xlsm SHEET1 SHEET2 MODULE.bas...

The workbook has two empty sheets named SHEET1 and SHEET2 (code names Sheet1
and Sheet2), minimal styles and ``xl/vbaProject.bin`` holding each ``.bas``
file as a standard module (see vbaproject.py). A ``.bas`` file starts with
``Attribute VB_Name = "<name>"`` and is ASCII with CRLF line ends, as VBA's
own export writes it. A module whose last window does not compress is padded;
stderr says which module got how many bytes. A module named like a project
stream is refused. The package holds only the parts
Excel needs, stored uncompressed with fixed times, so the same input gives the
same bytes.
"""

import re
import sys
import zipfile
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import quoteattr

sys.path.insert(0, str(Path(__file__).resolve().parent))
from vbaproject import build_project  # noqa: E402

CODE_NAMES = ("Sheet1", "Sheet2")
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
# A ZIP time cannot be earlier than 1980-01-01; every part carries this one.
FIXED_TIME = (1980, 1, 1, 0, 0, 0)
BAD_SHEET_CHARS = set(':\\/?*[]')
BAS_HEADER = re.compile(rb'Attribute VB_Name = "([^"\r\n]*)"\r\n')


def content_types():
    overrides = [("/xl/workbook.xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml")]
    overrides += [(f"/xl/worksheets/sheet{i}.xml", "application/vnd.openxmlformats-"
                   "officedocument.spreadsheetml.worksheet+xml") for i in (1, 2)]
    overrides.append(("/xl/styles.xml",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"))
    return (DECLARATION +
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
            '<Default Extension="rels" '
            'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>' +
            "".join(f'<Override PartName="{part}" ContentType="{kind}"/>'
                    for part, kind in overrides) +
            "</Types>")


def relationships(targets):
    return (DECLARATION + f'<Relationships xmlns="{PKG_REL}">' +
            "".join(f'<Relationship Id="rId{i}" Type="{kind}" Target="{target}"/>'
                    for i, (kind, target) in enumerate(targets, 1)) +
            "</Relationships>")


def workbook(sheet_names):
    sheets = "".join(f'<sheet name={quoteattr(name)} sheetId="{i}" r:id="rId{i}"/>'
                     for i, name in enumerate(sheet_names, 1))
    return (DECLARATION + f'<workbook xmlns="{MAIN}" xmlns:r="{REL}">'
            '<workbookPr codeName="ThisWorkbook"/>'
            f"<sheets>{sheets}</sheets></workbook>")


def worksheet(code_name):
    return (DECLARATION + f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}">'
            f'<sheetPr codeName="{code_name}"/><sheetData/></worksheet>')


# The default font, the two fills Excel reserves (none and gray125), one border,
# one cell format and the Normal style.
STYLES = (DECLARATION + f'<styleSheet xmlns="{MAIN}">'
          '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
          '<fills count="2"><fill><patternFill patternType="none"/></fill>'
          '<fill><patternFill patternType="gray125"/></fill></fills>'
          '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border>'
          '</borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
          '</cellStyleXfs>'
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
          '</cellXfs>'
          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
          '</cellStyles></styleSheet>')


def check_sheet_names(sheet_names):
    """Raise ``ValueError`` unless there are two names Excel accepts for sheets."""
    if len(sheet_names) != 2:
        raise ValueError(f"give two sheet names, not {len(sheet_names)}")
    for name in sheet_names:
        # guard: sheet-name. Excel repairs the file on any other name.
        if not 1 <= len(name) <= 31 or BAD_SHEET_CHARS & set(name) or \
                name.startswith("'") or name.endswith("'") or \
                any(ord(c) < 32 for c in name) or name.upper() == "HISTORY":
            raise ValueError(f"sheet name {name!r} is not 1 to 31 characters without "
                             ": \\ / ? * [ ], control characters or an apostrophe at "
                             "either end, or is History, which Excel reserves")
    # guard: sheet-twice. Sheet names ignore case.
    if sheet_names[0].upper() == sheet_names[1].upper():
        raise ValueError(f"sheet name {sheet_names[1]} is used twice")


def workbook_bytes(sheet_names, modules):
    """The bytes of an .xlsm with two sheets and standard ``modules`` as
    ``(name, code)`` (see ``vbaproject.build_project``)."""
    sheet_names = list(sheet_names)
    check_sheet_names(sheet_names)
    parts = [
        ("[Content_Types].xml", content_types()),
        ("_rels/.rels", relationships([(f"{REL}/officeDocument", "xl/workbook.xml")])),
        ("xl/workbook.xml", workbook(sheet_names)),
        ("xl/_rels/workbook.xml.rels", relationships([
            (f"{REL}/worksheet", "worksheets/sheet1.xml"),
            (f"{REL}/worksheet", "worksheets/sheet2.xml"),
            (f"{REL}/styles", "styles.xml"),
            ("http://schemas.microsoft.com/office/2006/relationships/vbaProject",
             "vbaProject.bin")])),
        ("xl/worksheets/sheet1.xml", worksheet(CODE_NAMES[0])),
        ("xl/worksheets/sheet2.xml", worksheet(CODE_NAMES[1])),
        ("xl/styles.xml", STYLES),
        ("xl/vbaProject.bin", build_project(modules, CODE_NAMES)),
    ]
    out = BytesIO()
    with zipfile.ZipFile(out, "w") as package:
        for name, data in parts:
            info = zipfile.ZipInfo(name, FIXED_TIME)
            info.compress_type = zipfile.ZIP_STORED
            info.create_system = 0
            info.external_attr = 0
            package.writestr(info, data.encode("utf-8") if isinstance(data, str) else data)
    return out.getvalue()


def read_bas(path):
    """``(name, code)`` of a ``.bas`` file: the name from its first line,
    ``Attribute VB_Name = "<name>"``, and the code after that line."""
    data = Path(path).read_bytes()
    match = BAS_HEADER.match(data)
    # guard: bas-header. Without the line the module has no name.
    if match is None:
        raise ValueError(f'{path}: the first line is not Attribute VB_Name = "<name>" '
                         "ending in CRLF")
    return match.group(1).decode("ascii", "replace"), data[match.end():]


def main(argv):
    if len(argv) < 4:
        print(__doc__.strip().splitlines()[2].strip(), file=sys.stderr)
        return 2
    output, sheets, files = argv[0], argv[1:3], argv[3:]
    try:
        data = workbook_bytes(sheets, [read_bas(path) for path in files])
    except (OSError, ValueError) as error:
        print(f"xlsm.py: {error}", file=sys.stderr)
        return 1
    Path(output).write_bytes(data)
    return 0


if __name__ == "__main__":
    # UTF-8 whatever the console's code page: Windows' cp1252 cannot print every cell.
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
