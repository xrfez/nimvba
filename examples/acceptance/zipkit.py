#!/usr/bin/env python3
"""Stage, zip and check the Excel acceptance kit (run by ``nim acceptanceKit``).

    python3 -B zipkit.py BUILD OUT COMMIT            stage, zip, then check
    python3 -B zipkit.py --check BUILD OUT COMMIT    check what OUT holds
    python3 -B zipkit.py --keep-returned OUT         refuse a changed workbook

BUILD holds the DLLs and modules ``nim acceptanceKit`` built (``Stale.bas`` in
``BUILD/sidenew``). OUT gets the folder ``NimAccept`` (Acceptance.xlsm with the
six modules inside, the DLLs, README.txt, KIT.txt and ``modules/``) and
``NimAccept-Excel.zip`` of that folder. README.txt is README.md with its
time-limit marker filled from the risky rows. The check reopens the zip and
its workbook and fails on any difference from what was built.

When ``OUT/NimAccept/Acceptance.xlsm`` already exists and its SHA-256 is not the
one ``KIT.txt`` beside it records, staging refuses with one line naming that file
and saying to move it: nothing is deleted or written. A missing ``KIT.txt``, or
one that does not list the workbook, is rebuilt.
"""

import contextlib
import hashlib
import io
import re
import shutil
import struct
import sys
import warnings
import zipfile
from pathlib import Path, PurePosixPath

sys.path.insert(0, str(Path(__file__).resolve().parent / "book"))
from readbook import Book  # noqa: E402
from vbaproject import STANDARD, _chunk_padding  # noqa: E402
from xlsm import FIXED_TIME, read_bas, workbook_bytes  # noqa: E402

KIT = "NimAccept"
ZIP = "NimAccept-Excel.zip"
SHEETS = ("Results", "Work")
MODULES = ("MyLib", "Accept", "Gone", "Bits", "Stale", "Acceptance")
X64, X86 = 0x8664, 0x14C
# Gone.dll is left out: its row shows the error for a missing DLL.
DLLS = {"MyLib.dll": X64, "Accept.dll": X64, "AcceptNext.dll": X64, "Bits.dll": X86,
        "Stale.dll": X64}
README = Path(__file__).resolve().parent / "README.md"
ROWS = Path(__file__).resolve().parent / "rows.nim"
LIMITS = "@risky-limits@"
PADDED = re.compile(r"module (\w+): padded (\d+) bytes")
RISKY_KIND = re.compile(r"kind:\s*rkRisky\b")
DIGEST_LINE = re.compile(r"([0-9a-f]{64})  (\S+)")
NAMED = re.compile(r"[\w.-]+\.(?:xlsm|dll|bas|txt|zip)\b")
# The owner opens the workbook and, on the fallback, imports the modules.
HANDLED = (".xlsm", ".bas")


def sources(build):
    """``{staged path: built file}`` for every staged file that is copied as built."""
    found = {name: build / name for name in DLLS}
    for module in MODULES:
        # Stale.bas comes from the build of the newer ``ping`` in its own folder.
        folder = build / "sidenew" if module == "Stale" else build
        found[f"modules/{module}.bas"] = folder / f"{module}.bas"
    return found


def expected_files():
    """Every path in the kit folder, sorted, with ``/`` between folders."""
    return sorted(list(sources(Path())) + ["Acceptance.xlsm", "KIT.txt", "README.txt"])


def kit_files(folder):
    """The paths of the files under ``folder``, sorted."""
    return sorted(PurePosixPath(p.relative_to(folder)).as_posix()
                  for p in folder.rglob("*") if p.is_file())


def crlf_ascii(data, what):
    """``data`` with every line ending in CRLF; ``ValueError`` unless it is ASCII."""
    try:
        text = data.decode("ascii")
    except UnicodeDecodeError as error:
        raise ValueError(f"{what} is not ASCII (byte {error.start})") from None
    return text.replace("\r\n", "\n").replace("\n", "\r\n").encode("ascii")


def writer_padding(modules):
    """The workbook of ``modules`` and ``{module: bytes padded}`` as the writer reports it."""
    report = io.StringIO()
    with contextlib.redirect_stderr(report):
        data = workbook_bytes(SHEETS, modules)
    return data, {m.group(1): int(m.group(2)) for m in PADDED.finditer(report.getvalue())}


def kit_text(folder, commit):
    """KIT.txt: the commit and the SHA-256 of every other file of the kit."""
    lines = ["NimAccept, the Excel acceptance kit", f"commit {commit}", "",
             "SHA-256 of each file:"]
    for name in kit_files(folder):
        if name != "KIT.txt":
            lines.append(f"{hashlib.sha256((folder / name).read_bytes()).hexdigest()}  {name}")
    return ("\r\n".join(lines) + "\r\n").encode("ascii")


def limit_words(seconds):
    """``seconds`` as the owner reads them: whole minutes, otherwise seconds."""
    if seconds >= 60 and seconds % 60 == 0:
        minutes = seconds // 60
        unit = "minute" if minutes == 1 else "minutes"
        return f"{minutes} {unit}"
    unit = "second" if seconds == 1 else "seconds"
    return f"{seconds} {unit}"


def risky_limits(text):
    """``[(id, budget)]`` of every risky row in a rows.nim text, in table order.

    ``ValueError`` when the text has more risky rows than were read, so a row wrapped
    over lines drops out of the time table loudly, not silently.
    """
    found = []
    for line in text.splitlines():
        if "rkRisky" not in line or 'id: "' not in line or "budget:" not in line:
            continue
        row_id = line.split('id: "', 1)[1].split('"', 1)[0]
        budget = int(line.split("budget:", 1)[1].split(",", 1)[0].strip())
        found.append((row_id, budget))
    rows = len(RISKY_KIND.findall(text))
    # guard: limits-count. Every rkRisky row of the table must give a time line.
    if len(found) != rows:
        raise ValueError(f"read {len(found)} risky rows of {rows} in the rows table")
    return found


def limits_table(pairs):
    """The owner's two-column time table, left column first, from ``pairs``."""
    left_n = (len(pairs) + 1) // 2
    left, right = pairs[:left_n], pairs[left_n:]
    name_w = max(13, max(len(row_id) for row_id, _ in pairs))
    time_w = max(17, max(len(limit_words(budget)) for _, budget in pairs))
    lines = []
    for index, (row_id, budget) in enumerate(left):
        line = "    " + row_id.ljust(name_w) + limit_words(budget).ljust(time_w)
        if index < len(right):
            other_id, other_budget = right[index]
            line += other_id.ljust(name_w) + limit_words(other_budget)
        lines.append(line.rstrip())
    return "\n".join(lines)


def readme_text(rows_path=None):
    """README.md with ``@risky-limits@`` replaced by the risky rows' time table."""
    text = README.read_text(encoding="ascii")
    path = Path(rows_path) if rows_path is not None else ROWS
    pairs = risky_limits(path.read_text(encoding="utf-8"))
    if LIMITS not in text:
        raise ValueError(f"{README.name} has no {LIMITS} line")
    if not pairs:
        raise ValueError(f"no risky rows in {path}")
    return text.replace(LIMITS, limits_table(pairs))


def returned_workbook(out):
    """The refusal text when ``out/NimAccept/Acceptance.xlsm`` was changed after the build.

    None when the workbook is absent, when ``KIT.txt`` is missing or not ASCII, or when
    ``KIT.txt`` does not list the workbook: a half-built folder is rebuilt. The text names
    the file and says to move it; it has no ``zipkit.py:`` prefix.
    """
    folder = Path(out) / KIT
    workbook = folder / "Acceptance.xlsm"
    if not workbook.is_file():
        return None
    kit = folder / "KIT.txt"
    if not kit.is_file():
        return None
    try:
        text = kit.read_text(encoding="ascii")
    except UnicodeError:
        return None
    listed = None
    for line in text.splitlines():
        match = DIGEST_LINE.fullmatch(line)
        if match and match.group(2) == "Acceptance.xlsm":
            listed = match.group(1)
            break
    if listed is None:
        return None
    actual = hashlib.sha256(workbook.read_bytes()).hexdigest()
    # guard: returned. A workbook saved after the build is kept; nothing is deleted or written.
    if actual != listed:
        return f"{workbook} was changed after the kit was built; move it to build again"
    return None


def stage(build, out, commit, rows_path=None):
    """Write ``OUT/NimAccept`` from ``build``; return ``{module: bytes padded}``.

    ``rows_path`` is the row table the time limits are read from; None is rows.nim.
    ``ValueError`` when the workbook was changed after the build: nothing is deleted
    or written, and the message names the file and says to move it.
    """
    # guard: returned-stop. Refuse before the folder is removed.
    refused = returned_workbook(out)
    if refused is not None:
        raise ValueError(refused)
    folder = out / KIT
    if folder.exists():
        shutil.rmtree(folder)
    (folder / "modules").mkdir(parents=True)
    for name, built in sources(build).items():
        shutil.copyfile(built, folder / name)
    # guard: limits. The time table comes from the risky rows, not a hand copy.
    text = readme_text(rows_path)
    (folder / "README.txt").write_bytes(crlf_ascii(text.encode("ascii"), str(README)))
    modules = [read_bas(folder / "modules" / f"{m}.bas") for m in MODULES]
    data, padding = writer_padding(modules)
    for module, count in padding.items():
        print(f"zipkit.py: module {module} padded with {count} bytes")
    (folder / "Acceptance.xlsm").write_bytes(data)
    (folder / "KIT.txt").write_bytes(kit_text(folder, commit))
    return padding


def write_zip(folder, path):
    """Zip ``folder`` as ``path``, members under ``NimAccept/``, the same bytes each time."""
    partial = path.with_name(path.name + ".part")
    with zipfile.ZipFile(partial, "w") as package:
        for name in kit_files(folder):
            info = zipfile.ZipInfo(f"{KIT}/{name}", FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = 0
            info.external_attr = 0
            package.writestr(info, (folder / name).read_bytes())
    partial.replace(path)


def machine(data):
    """The machine field of a PE file's header, or None when ``data`` is no PE file."""
    try:
        at = struct.unpack_from("<I", data, 0x3C)[0]
        if data[:2] != b"MZ" or data[at:at + 4] != b"PE\0\0":
            return None
        return struct.unpack_from("<H", data, at + 4)[0]
    except struct.error:
        return None


def olevba_modules(data):
    """``{module: code}`` as olevba reads the standard modules, or None without oletools."""
    try:
        with warnings.catch_warnings():
            # Its parser library warns about deprecated names on import.
            warnings.simplefilter("ignore")
            from oletools.olevba import VBA_Parser
    except ImportError:
        return None
    parser = VBA_Parser("Acceptance.xlsm", data=data)
    try:
        return {Path(vba_name).stem: code.encode("cp1252")
                for _, _, vba_name, code in parser.extract_macros()
                if vba_name.endswith(".bas")}
    finally:
        parser.close()


def check_workbook(data, basses, padding, notes):
    """Problems of the workbook ``data`` against the ``.bas`` texts ``{module: bytes}``."""
    problems = []
    book = Book(io.BytesIO(data))
    sheets = tuple(name for name, _ in book.sheets)
    # guard: sheets. RunAcceptance writes Worksheets(1) and Worksheets(2).
    if sheets != SHEETS:
        problems.append(f"workbook sheets are {sheets}, want {SHEETS}")
    want = {m: basses[m] + (_chunk_padding(4096 - padding[m]) if m in padding else b"")
            for m in MODULES if m in basses}
    modules, _ = book.modules()
    standard = [m for m in modules if m.kind == STANDARD]
    names = tuple(m.name for m in standard)
    if names != MODULES:
        problems.append(f"workbook modules are {names}, want {MODULES}")
    readers = [("readbook.py", {m.name: m.source for m in standard})]
    olevba = olevba_modules(data)
    if olevba is None:
        notes.append("modules read back by readbook.py; olevba not run (no oletools)")
    else:
        readers.append(("olevba", olevba))
        notes.append("modules read back by readbook.py and olevba")
    for reader, read in readers:
        for module, text in want.items():
            # guard: module-bytes. Each module is its .bas file, plus the reported padding.
            if read.get(module) != text:
                problems.append(f"{reader}: module {module} in the workbook differs from "
                                f"modules/{module}.bas" +
                                (f" padded {padding[module]} bytes" if module in padding else ""))
    return problems


def check_kit_txt(text, members, commit):
    """Problems of KIT.txt against the zip's ``{path: bytes}``."""
    problems = []
    if f"\r\ncommit {commit}\r\n" not in text:
        problems.append(f"KIT.txt does not name commit {commit}")
    listed = {}
    for line in text.split("\r\n"):
        match = DIGEST_LINE.fullmatch(line)
        if match:
            listed[match.group(2)] = match.group(1)
    want = sorted(name for name in members if name != "KIT.txt")
    if sorted(listed) != want:
        problems.append(f"KIT.txt lists {sorted(listed)}, want {want}")
    for name, digest in listed.items():
        # guard: kit-digest. A digest that does not match is a file changed after KIT.txt.
        if name in members and hashlib.sha256(members[name]).hexdigest() != digest:
            problems.append(f"KIT.txt: the SHA-256 of {name} does not match")
    return problems


def named_files(text):
    """File names the README gives: words ending .xlsm, .dll, .bas, .txt or .zip."""
    return sorted(set(NAMED.findall(text)))


def check_readme(data, staged):
    """Problems of README.txt: ASCII, CRLF, and the files it names against ``staged``."""
    problems = []
    try:
        text = data.decode("ascii")
    except UnicodeDecodeError:
        return ["README.txt is not ASCII"]
    # guard: readme-crlf. Notepad of older Windows shows a file with LF ends as one line.
    if "\n" in text.replace("\r\n", "") or "\r" in text.replace("\r\n", ""):
        problems.append("README.txt has a line not ending in CRLF")
    if "RunAcceptance" not in text:
        problems.append("README.txt does not name RunAcceptance")
    named = named_files(text)
    staged_names = {PurePosixPath(name).name for name in staged}
    # guard: readme-names. A file the README names must be in the kit.
    for name in named:
        if name not in staged_names:
            problems.append(f"README.txt names {name}, which is not staged")
    handled = sorted(name for name in staged_names if name.endswith(HANDLED))
    # guard: readme-handled. A file the owner opens or imports must be named.
    for name in handled:
        if name not in named:
            problems.append(f"README.txt does not name {name}")
    return problems


def check(build, out, commit, padding=None):
    """Every problem of ``OUT``'s zip and folder against ``build``, and notes on what
    ran. ``padding`` is what the writer reported; None asks the writer again."""
    problems, notes = [], []
    folder, want = out / KIT, expected_files()
    with zipfile.ZipFile(out / ZIP) as package:
        members = {}
        for info in package.infolist():
            if info.filename.startswith(f"{KIT}/"):
                members[info.filename[len(KIT) + 1:]] = package.read(info)
            else:
                members[info.filename] = package.read(info)
    # guard: file-list. Exactly the kit's files, in the folder and in the zip.
    if sorted(members) != want:
        problems.append(f"the zip holds {sorted(members)}, want {want}")
    if kit_files(folder) != want:
        problems.append(f"{folder} holds {kit_files(folder)}, want {want}")
    for name, data in members.items():
        staged = folder / name
        if staged.is_file() and staged.read_bytes() != data:
            problems.append(f"zip member {name} differs from the staged file")
    for name, built in sources(build).items():
        # guard: as-built. A staged file is the file the build wrote.
        if name in members and members[name] != built.read_bytes():
            problems.append(f"{name} differs from the built {built}")
    for name, want_machine in DLLS.items():
        # guard: machine. Bits.dll is 32-bit for its row; every other DLL is x64.
        if name in members and machine(members[name]) != want_machine:
            found = machine(members[name])
            problems.append(f"{name} has machine {'none' if found is None else hex(found)}, "
                            f"want {hex(want_machine)}")
    basses, headers = {}, {}
    for module in MODULES:
        bas = members.get(f"modules/{module}.bas")
        headers[module] = f'Attribute VB_Name = "{module}"\r\n'.encode("ascii")
        if bas is not None and not bas.startswith(headers[module]):
            problems.append(f'modules/{module}.bas does not start with Attribute VB_Name = '
                            f'"{module}"')
        elif bas is not None:
            basses[module] = bas
    if "Acceptance.xlsm" in members:
        if padding is None:
            padding = writer_padding([(m, b[len(headers[m]):]) for m, b in basses.items()])[1]
        problems += check_workbook(members["Acceptance.xlsm"], basses, padding, notes)
    if "KIT.txt" in members:
        problems += check_kit_txt(members["KIT.txt"].decode("ascii", "replace"), members,
                                  commit)
    if "README.txt" in members:
        problems += check_readme(members["README.txt"], members)
        # guard: readme-render. The staged README is what readme_text() renders from rows.nim now.
        rendered = crlf_ascii(readme_text().encode("ascii"), str(README))
        if members["README.txt"] != rendered:
            problems.append("README.txt differs from README.md with the time table of rows.nim")
    return problems, notes


def main(argv):
    if argv[:1] == ["--keep-returned"]:
        if len(argv) != 2:
            print("zipkit.py: --keep-returned needs the output folder", file=sys.stderr)
            return 2
        refused = returned_workbook(Path(argv[1]))
        # guard: returned-flag. The early check exits here, before any build.
        if refused is not None:
            print(f"zipkit.py: {refused}", file=sys.stderr)
            return 1
        return 0
    only_check = argv[:1] == ["--check"]
    if only_check:
        argv = argv[1:]
    if len(argv) != 3:
        print(__doc__.strip().splitlines()[2].strip(), file=sys.stderr)
        return 2
    build, out, commit = Path(argv[0]), Path(argv[1]), argv[2]
    try:
        padding = None
        if not only_check:
            padding = stage(build, out, commit)
            write_zip(out / KIT, out / ZIP)
        problems, notes = check(build, out, commit, padding)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as error:
        print(f"zipkit.py: {error}", file=sys.stderr)
        return 1
    for problem in problems:
        print(f"zipkit.py: {problem}", file=sys.stderr)
    if problems:
        return 1
    for note in notes:
        print(f"zipkit.py: {note}")
    print(f"zipkit.py: checked {out / ZIP}: {len(expected_files())} files as built")
    return 0


if __name__ == "__main__":
    # UTF-8 whatever the console's code page: Windows' cp1252 cannot print every cell.
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main(sys.argv[1:]))
