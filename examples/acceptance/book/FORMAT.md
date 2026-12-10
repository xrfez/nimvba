# The workbook writer: what is certain, what is chosen, what is guessed

`vbaproject.py` writes `xl/vbaProject.bin`, `xlsm.py` the `.xlsm` package around it, and
`readbook.py` reads cell values and modules back from a workbook Excel saved. No Excel,
LibreOffice or Office library exists where they were written; a workbook from this writer has
since been opened, compiled and run by Excel 365 64-bit on Windows. This file separates what the published specifications fix, what is one of
several allowed forms, and what Excel does that no specification states.

Sources: [MS-CFB] (Compound File Binary File Format), [MS-OVBA] (Office VBA File Format
Structure), ECMA-376 Part 1 (SpreadsheetML) and Part 2 (Open Packaging Conventions). No copy
of them is in this repository; section numbers are cited as published and were not checked
against a copy here. Two checks stand in for one: the compressor reproduces the three worked
examples of [MS-OVBA] 3.2 byte for byte in both directions, and an independent reader
(olefile 0.47 with its strict defect level, and olevba from oletools 0.60.2, run by hand,
not a dependency) opened a written workbook, listed every stream and decompressed every
module to the source that went in, plus the blank lines of a padded module (below).

## Certain from the specifications

- Compound file header ([MS-CFB] 2.2): signature `D0CF11E0A1B11AE1`, minor version `0x003E`,
  major version 3 with 512-byte sectors (shift 9), 64-byte mini sectors (shift 6), byte order
  `0xFFFE`, directory sector count 0 for version 3, mini stream cutoff 4096, the first 109
  FAT sector locations in the header and unused ones `FREESECT`.
- Sector chains ([MS-CFB] 2.3, 2.4): every chain ends with `ENDOFCHAIN` (`0xFFFFFFFE`); FAT
  sectors are marked `FATSECT` (`0xFFFFFFFD`); unused entries are `FREESECT`.
- Streams under 4096 bytes live in the mini stream ([MS-CFB] 2.6.3, 2.5), which is the root
  entry's stream; its size is the root entry's size.
- Directory entries ([MS-CFB] 2.6): 128 bytes; the name in UTF-16 with its terminator, at most
  31 characters, and its length in bytes counting the terminator; root type 5, storage 1,
  stream 2; storages have start sector and size 0; unused entries are zero with sibling and
  child ids `NOSTREAM`. Stream entries' times are zero.
- The directory of each storage is a red-black tree ordered by name length first, then by
  upper-case code points ([MS-CFB] 2.6.4).
- The VBA project ([MS-OVBA] 2.2, 2.3): `PROJECT`, `PROJECTwm`, storage `VBA` with `dir`,
  `_VBA_PROJECT` and one stream per module named by `MODULESTREAMNAME`.
- `dir` ([MS-OVBA] 2.3.4.2) is compressed and holds, in this order: PROJECTSYSKIND, PROJECTLCID
  (`0x0409`), PROJECTLCIDINVOKE (`0x0409`), PROJECTCODEPAGE, PROJECTNAME, PROJECTDOCSTRING,
  PROJECTHELPFILEPATH, PROJECTHELPCONTEXT, PROJECTLIBFLAGS (0), PROJECTVERSION (whose Reserved
  field is 4 although 6 bytes follow), PROJECTCONSTANTS, the references, PROJECTMODULES with its
  count and PROJECTCOOKIE, each MODULE (NAME, NAMEUNICODE, STREAMNAME, DOCSTRING, OFFSET,
  HELPCONTEXT, COOKIE, TYPE, Terminator `0x002B`), then the Terminator `0x0010` and 4 zero bytes.
  `test_dir_records_in_the_specified_order` asserts every id and size.
- A module stream is its performance cache followed by the compressed source; MODULEOFFSET
  gives where the source starts ([MS-OVBA] 2.3.4.3), here 0.
- `_VBA_PROJECT` ([MS-OVBA] 2.3.4.1) starts `CC 61`, then a 2-byte version, a zero byte and 2
  reserved bytes, then the performance cache, which a reader of the format does not need.
- Compression ([MS-OVBA] 2.4.1): the container signature `0x01`, chunk headers with signature
  `0b011`, size minus 3 and the compressed flag, raw chunks of exactly 4096 bytes, copy tokens
  whose offset and length split depends on the position in the chunk (2.4.1.3.19.1).
- `PROJECT` ([MS-OVBA] 2.3.1): `ID`, one `Document=<name>/&H00000000` or `Module=<name>` line
  per module, `Name`, `HelpContextID`, then `CMG`, `DPB`, `GC` encrypted by 2.4.3 (protection
  state 0, no password as one 0x00 byte, visibility 0xFF), a blank line and
  `[Host Extender Info]`. `PROJECTwm` (2.3.3): each name in MBCS and UTF-16, each with its
  terminator, then `0x0000`.
- The package (ECMA-376 Part 2; Part 1 12.3): the content type
  `application/vnd.ms-excel.sheet.macroEnabled.main+xml` for the workbook part of an `.xlsm`,
  `application/vnd.ms-office.vbaProject` for the VBA part reached from the workbook by the
  relationship `http://schemas.microsoft.com/office/2006/relationships/vbaProject`; ZIP items
  stored or deflated; `sheetPr codeName` and `workbookPr codeName` name the document modules.
- Reading cells (ECMA-376 Part 1 18.3.1.4, 18.18.11): `t` absent or `n` number, `s` shared
  string index, `inlineStr`, `str` (a formula's text), `b`, `e`; strings escape characters as
  `_xHHHH_` (22.9.2.19).

## Choices among allowed forms

- Red-black tree: a correct one, not all black. All black is a correct red-black tree only
  when every path has the same length, which a sorted list of 7 names (as in `VBA`) does not
  give. The tree is built by halving the sorted names; where the deepest level is not full its
  nodes are red. `test_directory_is_a_red_black_tree` checks root black, no red under red,
  equal black heights and the order, for 1 to 39 entries.
- Compression: real compression with copy tokens, not literal-only chunks. Literal-only cannot
  hold a 4096-byte block (4096 bytes and 512 flag bytes exceed the 4098-byte chunk), so those
  would be raw chunks anyway, and a short final block between 3641 and 4095 bytes fits in
  neither form. Copy tokens refer only to positions where an earlier token starts, nearest
  first among matches of equal length: that rule reproduces the worked examples of 3.2.2 byte
  for byte, while the pseudocode of 2.4.1.3.19.4, as read here, also tries every position
  inside earlier matches and gives other offsets for the same text. Both decode to the same
  bytes. The generic compressor refuses a short final block that does not compress, rather
  than storing it raw: a raw chunk always holds 4096 bytes (2.4.1.3.10 pads it with zeros),
  and the zeros would come back as part of the text. Module text that would hit that refusal
  is padded with trailing blank lines (CRLF, one space before a CRLF when the count is odd)
  until the block is exactly 4096 bytes and stored raw; stderr says which module got how many
  bytes. A count of one is a single space. Random bytes still reach the refusal.
- Layout: FAT sectors, directory, mini FAT, mini stream, then the large streams in order. At
  most 109 FAT sectors (about 7 MB of file), so no DIFAT sectors are written; more is refused.
- All class ids, state bits and times zero; the root entry black.
- `_VBA_PROJECT` is the 7-byte header with version `0xFFFF` and no performance cache. As read
  here, 2.3.4.1 gives `0xFFFF` as the version to write and has a reader ignore it; that wording
  was not checked against a copy.
- `dir`: SysKind 3 (64-bit Windows, the one target), code page 1252, project name
  `VBAProject`, version 1.0, cookies `0xFFFF`, empty doc strings, help file and constants.
  MODULENAMEUNICODE is written; the optional PROJECTCOMPATVERSION, MODULEREADONLY and
  MODULEPRIVATE are not. No references (see the guesses).
- `PROJECT`: a fixed project GUID and encryption seed 0 (no ignored bytes), so the bytes are
  the same each time; no `VersionCompatible32`, no `[Workspace]` section. The one host
  extender line is the one Office writes for VBE.
- Document modules: `ThisWorkbook` with `VB_Base` `{00020819-...}` and `Sheet1`, `Sheet2`
  with `{00020820-...}`, each with the eight attribute lines Excel stores.
- A standard module is stored as `Attribute VB_Name = "<name>"` and the given code, as a
  `.bas` file reads, except a padded module: where the last stretch of its text is shorter
  than 4096 bytes and does not compress, trailing blank lines (CRLF, with one space where an
  odd count is needed, so the text can end in a lone space) fill that stretch to 4096 bytes,
  and stderr says how many bytes the module got. The code must be ASCII lines ending in CRLF,
  and its first line must not be an `Attribute` line. A module may not be named like one of
  the project's own streams, case ignored: `dir`, `_VBA_PROJECT`, `PROJECT`, `PROJECTwm` or
  any name starting `__SRP_`; the writer refuses such a name with a message.
- Package: no `docProps`, no `bookViews`, no `calcChain`, no theme; styles with one font, the
  two fills Excel reserves (none and gray125), one border, one format and the Normal style.
  ZIP items stored, not deflated, with time 1980-01-01 00:00 and system 0, so the bytes do not
  depend on the zlib build; `test_bytes_are_fixed` pins the SHA-256 of one workbook.
- Reader: prints from A1 to the last used row and column; numbers with 17 significant digits
  (`.17g`), so each prints the exact double; dates come out as the serial numbers Excel
  stores; `t="d"` and other types are refused, not guessed.

## Not specified: guesses about Excel, and what Excel shows if one is wrong

Excel's messages are quoted as recalled; the words may differ slightly.

| Guess | If wrong, Excel shows |
|---|---|
| Excel compiles from source a project whose `_VBA_PROJECT` has version `0xFFFF` and no cache. | A message like "We found a problem with some content ... Do you want us to try to recover as much as we can?", then "Removed Part: /xl/vbaProject.bin part. (Visual Basic for Applications (VBA))": the workbook opens with no modules. |
| A project with no references compiles: VBA and the Excel library are the host's and never listed; OLE Automation and the Office library, which Excel lists in its own files, are not needed by the modules. | Debug, Compile stops on a name from those libraries ("User-defined type not defined"); or, if Excel needs them listed, the removed-part message above. |
| A `dir` without PROJECTCOMPATVERSION and the optional module records is read as Excel reads its own older files. | The removed-part message above, or the VBA editor shows no modules. |
| `CMG`, `DPB`, `GC` encrypted with the project key summed over the `ID` text with its braces are read as "not protected, visible". | The VBA editor asks for a password or says the project is unviewable. |
| Excel matches `sheetPr`/`workbookPr` `codeName` to the document modules by name. | Extra modules such as `Sheet11` or `ThisWorkbook1` appear beside the written ones. |
| Excel opens a package without `docProps`, `bookViews` or a theme, with stored (not deflated) ZIP items. | "Excel cannot open the file ... because the file format or file extension is not valid", or the recover message with "Repaired Records". |
| SysKind 3 and the arbitrary project version are accepted from a project with no cache. | The removed-part message above. |
| Excel accepts a padded module: trailing blank lines, and a last line holding one space with no CRLF after it. | A compile error naming the module's last line, or the removed-part message above. |
| The sources compile: lines longer than VBA's limit or other compile errors are not checked here. | "Compile error" on Debug, Compile, naming the line. |

Not a format question, but seen first: a workbook copied from a download or another computer
carries the "mark of the web", and Excel then shows "Microsoft has blocked macros from running
because the source of this file is untrusted" until Unblock is ticked in the file's
Properties. In every case above the fallback is the same: make a new macro-enabled workbook
in the same folder and import the `.bas` files.
