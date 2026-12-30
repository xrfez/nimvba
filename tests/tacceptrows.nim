## The rows of the Excel acceptance kit (`examples/acceptance/rows.nim`): every row's
## expectation says `ok` to a planted good `got` and `FAIL` with the first difference to a
## planted bad one; ids, order and budgets keep a crash from losing rows; the digest of the
## 200,000 x 96 rows counts wrong cells.
## Saw fail first: with the value compare in `same` reduced to the kinds, every planted bad
## `got` that differs only in a value was judged `ok`; with z-make moved before i-still,
## `risky_last` failed. With the column-3 compare removed, f-text's bad plant was judged
## `ok`; with the `#NUM!` compare removed, g-special's was; with the prefix compare removed,
## h-selfcheck's was. With `r`, `specials` or `MyLib.addInts` marked `{.vbaExport.}`, or
## `sample` marked `{.vbaFormula.}`, `rows_and_cell_marks_agree` failed; so did it with
## `c-greet` taken off the refusal list. With `c-greet` expecting greet's text, its planted
## bad `got` was judged `ok`; with `b-greet`'s call renamed, no row called `greet` from VBA.
## With Piece's `ElseIf IsError` absent, `judge_keeps_what_got_held` failed.
## With `On Error GoTo Failed` taken out of `j-xlm`, the trap check failed with
## "j-xlm lost its trap".
## With z-loop missing, loop_report failed with "no row named z-loop".
## With the cleanup or midnight guard removed, loop_runner lost that guard; so it did with
## either comparison of the VBA and DLL results, or either size check before it, removed.
## With z-loop's fields left at the three of a shorter line, loop_report refused the good line.
## With passes parsed as seconds, loop_report accepted passes=-1.5. With either output array
## declared As Variant, loop_runner failed on its missing Double array declaration.
## With z-cost missing, cost_report failed with "no row named z-cost". With its
## measurement check bypassed, or the end check removed, it accepted trailing text.
## With the label and number check removed, it accepted "allocate=". With the
## finite-number check removed, it accepted "allocate=NaN".
import std/[assertions, json, os, osproc, strutils]
import nimvba
from nimvba/codegen import NimvbaVersion
from nimvba/excelnames import isExcelFunction
from nimvba/vbanames import isVbaKeyword
import ../examples/acceptance/kit
import ../examples/acceptance/rows
import vbakeywords

const folder = "C:\\Book"

func n(x: float64): Cell =
  numberCell(x)
func t(s: string): Cell =
  stringCell(s)
func e(): Cell =
  emptyCell()
func err(code: int32): Cell =
  errorCell(code)
func b(x: bool): Cell =
  booleanCell(x)

const
  valueCode = 0x800A07DF'i32
  numCode = 0x800A07F4'i32
  nameCode = 0x800A07ED'i32

func fText(): seq[seq[Cell]] =
  ## S, T and U for f-text, with T equal to the library column so no fact is listed.
  var want: seq[seq[Cell]]
  for row in kitRows:
    if row.id == "f-text":
      want = row.expect.cells
  doAssert want.len == kitTexts.len
  for i, s in kitTexts:
    result.add @[t(s), want[i][0], want[i][0]]

func table(
    rows, cols: int, value: proc(r, c: int): float64 {.noSideEffect, nimcall.}
): seq[seq[Cell]] =
  ## A table whose cell (r, c), both from 1, holds `value(r, c)`.
  for r in 1 .. rows:
    var line: seq[Cell]
    for c in 1 .. cols:
      line.add n(value(r, c))
    result.add line

func changed(cells: seq[seq[Cell]], r, c: int, x: Cell): seq[seq[Cell]] =
  result = cells
  result[r - 1][c - 1] = x

func digest(id, wrong, first: string): seq[seq[Cell]] =
  @[@[t"digest", t(id), t(wrong), t(first)]]

type Plant = object
  id: string
  good: seq[seq[Cell]] ## judged `ok`
  bad: seq[seq[Cell]] ## judged `FAIL`
  says: string ## the start of the detail `bad` gets
  mark: float64 ## the marked seconds `bad` is judged with
  fact: bool ## a fact row: `good` and `bad` both report `fact`, never `FAIL`

let
  times2 = table(
    10,
    4,
    proc(r, c: int): float64 =
      float64(2 * (10 * r + c)),
  )
  times3 = table(
    10,
    4,
    proc(r, c: int): float64 =
      float64(3 * (10 * r + c)),
  )
  shares = table(
    10,
    4,
    proc(r, c: int): float64 =
      (10 * r + c) / (40 * r + 10),
  )
  summary = @[@[t"numbers", n(40)], @[t"rows", n(10)]]
  putRow = @[@[n(1), n(2), n(3)], @[e(), e(), e()]]
  missing =
    "ERROR 20001 Gone: Gone.dll was not found beside this workbook " &
    "(C:\\Book\\Gone.dll). Copy it into that folder."
  excel1004 = "ERROR 1004 Microsoft Excel: Application-defined or object-defined error"
  typedText =
    "ERROR 20003 MyLib: normalizeRows: values: a typed array cannot hold this " &
    "value; declare the variable As Variant"
  specialCells = @[
    @[err(numCode), err(numCode), err(numCode)],
    @[err(numCode), err(numCode), err(numCode)],
  ]
  failed = @[@[t"ERROR 13 VBAProject: Type mismatch"]]
  replaced = @[
    @[
      t(
        "ERROR 20001 Accept: version: Accept.dll was replaced while Excel ran and " &
          "VBA still holds the old copy. Close Excel and open the workbook again."
      )
    ]
  ]
  costLine =
    "ns per cell: wall clock, allocate=0.0, free=1.0, write text=2.0, " &
    "read text=3.0, map numbers stored as text=4.0, map plain numbers=5.0, map words=6.0"
  loopLine =
    "seconds: read 20000 x 96=.03125, passes=16, times 3 VBA 20000 x 96=.25, " &
    "passes=2, times 3 DLL 20000 x 96=.125, passes=4, write 20000 x 96=.75, passes=1, " &
    "median VBA 20000 x 96=2.5, passes=1, median DLL 20000 x 96=.0625, passes=8, " &
    "write 20000 x 1=1E-02, passes=50, cell by cell 2000 x 96=9, passes=1"
  plants = @[
    Plant(
      id: "a-place",
      good: @[
        @[
          t"16.0",
          t"Windows (64-bit) NT 10.00",
          t(folder),
          t("c:\\book\\ACCEPT.dll"),
          t"commit abc",
          t"first",
        ]
      ],
      bad: @[
        @[
          t"16.0",
          t"Windows (64-bit) NT 10.00",
          t(folder),
          t("C:\\Other\\Accept.dll"),
          t"commit abc",
          t"first",
        ]
      ],
      says:
        "Accept.dll was loaded from C:\\Other\\Accept.dll, want C:\\Book\\Accept.dll",
    ),
    Plant(
      id: "b-add",
      good: @[@[n(7)]],
      bad: @[@[t"7"]],
      says: "row 1, column 1: got \"7\", want 7",
    ),
    Plant(
      id: "b-overflow",
      good: @[@[t"ERROR 20003 MyLib: addInts: over- or underflow"]],
      bad: @[@[n(-2147483648.0)]],
      says: "got -2147483648, want \"ERROR 20003 MyLib: addInts",
    ),
    Plant(
      id: "b-scale",
      good: times3,
      bad: times3.changed(2, 3, n(7)),
      says: "row 2, column 3: got 7, want 69",
    ),
    Plant(
      id: "b-summarize",
      good: summary,
      bad: summary.changed(2, 2, n(4)),
      says: "row 2, column 2: got 4, want 10",
    ),
    Plant(
      id: "b-greet",
      good: @[@[t"hello, Jörg 😀"]],
      bad: @[@[t"hello, Jörg ??"]],
      says: "row 1, column 1: got \"hello, Jörg ??\", want \"hello, Jörg 😀\"",
    ),
    Plant(
      id: "b-greet-empty",
      good: @[@[t"ERROR 20003 MyLib: greet: name is empty"]],
      bad: @[@[e()]],
      says: "got Empty, want \"ERROR 20003 MyLib: greet: name is empty\"",
    ),
    Plant(
      id: "b-twice",
      good: times2,
      bad: times2.changed(10, 4, err(valueCode)),
      says: "row 10, column 4: got #VALUE!, want 208",
    ),
    Plant(
      id: "b-normalize",
      good: shares,
      bad: table(
        10,
        4,
        proc(r, c: int): float64 =
          float64(10 * r + c),
      ),
      says: "row 1, column 1: got 11, want 0.22",
    ),
    Plant(
      id: "b-areas",
      good: @[
        @[
          t("ERROR 20003 MyLib: summarize: cells: a Range with more " & "than one area")
        ]
      ],
      bad: summary,
      says: "got a table of 2 x 2, want \"ERROR 20003",
    ),
    Plant(
      id: "b-words",
      good: @[@[n(2), n(3), n(4), n(5), n(6)]],
      bad: @[@[n(2), n(3), n(1), n(5), n(6)]],
      says: "row 1, column 3: got 1, want 4",
    ),
    Plant(
      id: "c-add",
      good: @[@[n(23)]],
      bad: @[@[err(nameCode)]],
      says: "row 1, column 1: got #NAME?, want 23",
    ),
    Plant(
      id: "c-scale",
      good: times3,
      bad: times3[0 .. 8],
      says: "shape: got 9 x 4, want 10 x 4",
    ),
    Plant(
      id: "c-summarize",
      good: summary,
      bad: summary[0 .. 0],
      says: "shape: got 1 x 2, want 2 x 2",
    ),
    Plant(
      id: "c-greet",
      good: @[@[err(valueCode)]],
      bad: @[@[t"hello, Jörg"]],
      says: "row 1, column 1: got \"hello, Jörg\", want #VALUE!",
    ),
    Plant(
      id: "c-twice", good: times2, bad: @[@[e()]], says: "shape: got 1 x 1, want 10 x 4"
    ),
    Plant(
      id: "c-build",
      good: @[@[t"first"]],
      bad: @[@[t"next"]],
      says: "row 1, column 1: got \"next\", want \"first\"",
    ),
    Plant(
      id: "d-list",
      good: @[@[t"Double()", n(0.25), n(0.75)]],
      bad: @[@[t"Variant()", n(0.25), n(0.75)]],
      says: "row 1, column 1: got \"Variant()\", want \"Double()\"",
    ),
    Plant(
      id: "d-cell",
      good: @[@[n(1)]],
      bad: @[@[n(4)]],
      says: "row 1, column 1: got 4, want 1",
    ),
    Plant(
      id: "d-double",
      good: @[@[t"Double()", n(0.25), n(0.75), n(0.5), n(0.5)]],
      bad: @[@[t"Double()", n(0.25), n(0.5), n(0.5), n(0.5)]],
      says: "row 1, column 3: got 0.5, want 0.75",
    ),
    Plant(
      id: "d-long",
      good: @[@[t(typedText)]],
      bad: @[@[t(typedText[0 .. ^20])]],
      says: "got \"ERROR 20003 MyLib: normalizeRows: values: a typed",
    ),
    Plant(
      id: "d-long-kept",
      good: @[@[t"Long()", n(1), n(3)]],
      bad: @[@[t"Long()", n(0.25), n(0.75)]],
      says: "row 1, column 2: got 0.25, want 1",
    ),
    Plant(
      id: "d-same",
      good: @[@[n(110), n(120)], @[n(210), n(220)]],
      bad: @[@[n(12), n(13)], @[n(22), n(23)]],
      says: "row 1, column 1: got 12, want 110",
    ),
    Plant(
      id: "d-same-typed",
      good: @[@[t"Double()", n(10), n(20), n(30), n(40)]],
      bad: @[@[t"Double()", n(2), n(3), n(4), n(5)]],
      says: "row 1, column 2: got 2, want 10",
    ),
    Plant(
      id: "e-list",
      good: putRow,
      bad: @[@[n(1), n(2), n(3)], @[n(1), n(2), n(3)]],
      says: "row 2, column 1: got 1, want Empty",
    ),
    Plant(
      id: "e-one-row",
      good: putRow,
      bad: putRow.changed(1, 3, n(0)),
      says: "row 1, column 3: got 0, want 3",
    ),
    Plant(
      id: "e-empty-list",
      good: @[@[t(excel1004)]],
      bad: @[@[e()]],
      says: "got Empty, want Excel's error 1004",
    ),
    Plant(
      id: "e-zero-rows",
      good: @[@[t(excel1004)]],
      bad: @[@[t"ERROR 13 VBAProject: Type mismatch"]],
      says: "got \"ERROR 13 VBAProject: Type mismatch\", want Excel's error 1004",
    ),
    Plant(
      id: "e-untouched",
      good: @[@[e(), e(), e()], @[e(), e(), e()], @[e(), e(), e()]],
      bad: @[@[e(), e(), e()], @[e(), n(0), e()], @[e(), e(), e()]],
      says: "row 2, column 2: got 0, want Empty",
    ),
    Plant(
      id: "f-text",
      good: fText(),
      bad: fText().changed(1, 3, n(0)),
      says: "row 1, column 3: got 0, want 5",
    ),
    Plant(
      id: "g-special",
      good: @[
        @[n(NaN), n(Inf), n(NegInf)], @[e(), e(), e()], @[n(1e308), err(numCode), e()]
      ],
      bad: @[@[n(NaN), n(Inf), n(NegInf)], @[e(), e(), e()], @[n(1e308), n(1), e()]],
      says: "row 3, column 2: got 1, want #NUM!",
    ),
    Plant(
      id: "g-err",
      fact: true,
      good: @[@[n(0)]],
      bad: @[@[n(11)]],
      says: "Err.Number after a library call that followed error 11: 11; Err was kept",
    ),
    Plant(
      id: "h-selfcheck",
      good: @[@[t("ok, nimvba " & NimvbaVersion)]],
      bad: @[@[t"element 1: nimvba_about failed"]],
      says: "got \"element 1: nimvba_about failed\", want text starting with \"ok\"",
    ),
    Plant(
      id: "i-missing",
      good: @[@[t(missing)]],
      bad: @[@[t(missing.replace("C:\\Book", "C:\\Other"))]],
      says:
        "got \"ERROR 20001 Gone: Gone.dll was not found beside this workbook (C:\\Other",
    ),
    Plant(
      id: "i-missing-again",
      good: @[@[t(missing)]],
      bad: @[@[n(1)]],
      says: "got 1, want \"" & missing & "\"",
    ),
    Plant(
      id: "i-32bit",
      good: @[
        @[
          t(
            "ERROR 20001 Bits: C:\\Book\\Bits.dll is not a 64-bit " &
              "Windows library (Windows error 193)."
          )
        ]
      ],
      bad: @[
        @[
          t(
            "ERROR 20001 Bits: Bits.dll was not found beside this workbook " &
              "(C:\\Book\\Bits.dll). Copy it into that folder."
          )
        ]
      ],
      says: "got \"ERROR 20001 Bits: Bits.dll was not found",
    ),
    Plant(
      id: "i-stale",
      good: @[
        @[
          t(
            "ERROR 20002 Stale: Stale.bas does not match Stale.dll " &
              "(ping changed or is missing). Import the Stale.bas built with this DLL."
          )
        ]
      ],
      bad: @[@[t"ERROR 20003 Stale: ping: 1"]],
      says: "got \"ERROR 20003 Stale: ping: 1\"",
    ),
    Plant(
      id: "i-still",
      good: @[@[n(3)]],
      bad: @[@[t(missing.replace("Gone", "MyLib"))]],
      says: "ERROR 20001 MyLib: MyLib.dll was not found",
    ),
    Plant(
      id: "j-time-vba",
      fact: true,
      good: @[@[n(100001)]],
      bad: failed,
      mark: 2.5,
      says: "ERROR 13 VBAProject: Type mismatch",
    ),
    Plant(
      id: "j-time-formula",
      fact: true,
      good: @[@[n(100001)]],
      bad: failed,
      says: "ERROR 13 VBAProject: Type mismatch",
    ),
    Plant(
      id: "j-names",
      fact: true,
      good: @[@[n(0), n(453), t""]],
      bad: failed,
      says: "ERROR 13 VBAProject: Type mismatch",
    ),
    Plant(
      id: "j-xlm",
      fact: true,
      good: @[
        @[
          n(1),
          n(120),
          t" step(1004)",
          t"refused",
          t"Error 2029",
          t" zoom(Error 2015)",
          n(123),
          n(1),
        ]
      ],
      bad: failed,
      says: "ERROR 13 VBAProject: Type mismatch",
    ),
    Plant(
      id: "z-special",
      good: specialCells,
      bad: specialCells.changed(1, 1, n(0)),
      says: "row 1, column 1: got 0, want #NUM!",
    ),
    Plant(
      id: "z-make",
      good: @[@[n(200_000), n(96)]],
      bad: @[@[n(199_999), n(96)]],
      says: "row 1, column 1: got 199999, want 200000",
    ),
    Plant(
      id: "z-put",
      good: @[@[n(101), n(20_000_096), e()]],
      bad: @[@[n(101), n(20_000_096), n(101)]],
      says: "row 1, column 3: got 101, want Empty",
    ),
    Plant(
      id: "z-read",
      good: digest("z-read", "0", ""),
      bad: digest("z-read", "3", "row 5, column 2: got 1, want 502"),
      says: "3 wrong cells; first: row 5, column 2: got 1, want 502",
    ),
    Plant(
      id: "z-return",
      good: digest("z-return", "0", ""),
      bad: digest("z-read", "0", ""),
      says: "got a digest for z-read, want z-return",
    ),
    Plant(
      id: "z-twice",
      good: digest("z-twice", "0", ""),
      bad: digest("z-twice", "0", ""),
      mark: 10.5,
      says: "slow: 10.50 s, limit 10.00 s",
    ),
    Plant(
      id: "z-writeback",
      good: digest("z-writeback", "0", ""),
      bad: @[@[err(valueCode)]],
      says: "got #VALUE!, want a digest",
    ),
    Plant(
      id: "z-close",
      good: @[@[t"closed"]],
      bad: @[@[e()]],
      says: "row 1, column 1: got Empty, want \"closed\"",
    ),
    Plant(id: "z-cost", good: @[@[t(costLine)]], bad: @[@[t""]], says: "got "),
    Plant(id: "z-loop", good: @[@[t(loopLine)]], bad: @[@[t""]], says: "got "),
    Plant(
      id: "z-swap",
      good: @[@[t"next"]],
      bad: @[@[t"first"]],
      says: "the old DLL is still bound",
    ),
    Plant(
      id: "z-swap-first", good: @[@[t"next"]], bad: replaced, says: replaced[0][0].text
    ),
    Plant(
      id: "z-swap-cell",
      good: @[@[t"first", t"next"]],
      bad: @[@[t"first", t"first"]],
      says:
        "the cell still shows the old DLL's \"first\"; before the recalculation the " &
        "cell showed \"first\"",
    ),
    Plant(
      id: "z-freed",
      good: @[@[n(10), b(true), t"next"]],
      bad: @[@[n(10), b(true), t"first"]],
      says: "version after 10 frees: got \"first\", " & "want \"next\"",
    ),
  ]

block cost_report:
  let good = verdict("z-cost", @[@[t(costLine)]], folder, 0, 0)
  doAssert good.status == "ok" and good.detail.startsWith(costLine),
    "z-cost good: " & good.detail
  var badLines = @["", costLine["ns per cell: ".len .. ^1], costLine & " extra"]
  for i in 0 .. 6:
    badLines.add costLine.replace("=" & $i & ".0", "=")
  badLines.add costLine.replace("allocate=", "")
  badLines.add costLine.replace("allocate=0.0", "allocate=NaN")
  for bad in badLines:
    let judged = verdict("z-cost", @[@[t(bad)]], folder, 0, 0)
    doAssert judged.status == "FAIL", "z-cost accepted " & bad

block loop_report:
  let good = verdict("z-loop", @[@[t(loopLine)]], folder, 0, 0)
  doAssert good.status == "ok" and good.detail.startsWith(loopLine),
    "z-loop good: " & good.detail
  var badLines = @[
    "",
    loopLine["seconds: ".len .. ^1],
    "FAIL: median differs at row 1",
    loopLine.replace(", passes=50", ""),
  ]
  for count in ["-1.5", "1.5", "0", "1e2"]:
    badLines.add loopLine.replace("passes=16", "passes=" & count)
  for number in [".03125", ".25", ".125", ".75", "2.5", ".0625", "1E-02", "9,"]:
    badLines.add loopLine.replace("=" & number, "=")
  for bad in badLines:
    let judged = verdict("z-loop", @[@[t(bad)]], folder, 0, 0)
    doAssert judged.status == "FAIL", "z-loop accepted " & bad

block planted_good_and_bad:
  # Check 1: one good and one bad `got` for every row, and no plant without its row.
  var ids: seq[string]
  for p in plants:
    ids.add p.id
    let good = verdict(p.id, p.good, folder, 1.0, 1.0)
    let bad = verdict(p.id, p.bad, folder, 1.0, p.mark)
    if p.fact:
      doAssert good.status == "fact", p.id & " good: " & good.status & " " & good.detail
      doAssert bad.status == "fact", p.id & " bad: " & bad.status & " " & bad.detail
    else:
      doAssert good.status == "ok", p.id & " good: " & good.status & " " & good.detail
      doAssert bad.status == "FAIL", p.id & " bad: " & bad.status & " " & bad.detail
    doAssert bad.detail.startsWith(p.says), p.id & " bad says: " & bad.detail
  for row in kitRows:
    doAssert row.id in ids, "no planted got for " & row.id
  doAssert ids.len == kitRows.len, "a plant for a row that does not exist"

block details:
  # What a passing row reports.
  doAssert verdict("a-place", plants[0].good, folder, 0, 0).detail ==
    "local; Excel 16.0 on Windows (64-bit) NT 10.00; kit commit abc"
  doAssert verdict("e-empty-list", @[@[t(excel1004)]], folder, 0, 0).detail == excel1004
  let put = verdict("z-put", @[@[n(101), n(20_000_096), e()]], folder, 7.5, 3.25)
  doAssert put.detail == "Excel took 3.25 s (a fact, not judged); row 7.50 s",
    put.detail
  let twice = verdict("z-twice", digest("z-twice", "0", ""), folder, 2, 1.5)
  doAssert twice.detail == "0 wrong cells; 1.50 s (limit 10.00 s); row 2.00 s",
    twice.detail
  doAssert verdict("b-add", @[@[n(7)]], folder, 0, 0).detail == ""
  doAssert verdict("f-text", fText(), folder, 0, 0).detail == ""
  doAssert verdict("f-text", @[@[n(5.0)]], folder, 0, 0).detail.startsWith("shape:")
  doAssert verdict("g-special", @[@[n(1.0)]], folder, 0, 0).detail.startsWith("shape:")
  var excelT = fText()
  excelT[2][1] = n(0)
  let differs = verdict("f-text", excelT, folder, 0, 0)
  doAssert differs.status == "ok" and
    differs.detail.startsWith("Excel T differs: row 3:"), differs.detail
  doAssert verdict(
    "g-special",
    @[@[n(NaN), n(Inf), n(NegInf)], @[e(), e(), e()], @[n(1e308), err(numCode), e()]],
    folder,
    0,
    0,
  ).detail == ""
  doAssert verdict("h-selfcheck", @[@[t("ok, nimvba " & NimvbaVersion)]], folder, 0, 0).detail ==
    "ok, nimvba " & NimvbaVersion

block timing_rows:
  # Each times 100,000 calls and reports the seconds with three decimals, never failing the
  # run, also across midnight. With `ekSeconds` judged `ok` (rows.nim), this block fails.
  for (id, call) in {
    "j-time-vba": "v = Accept.addLongs(k, 1)",
    "j-time-formula": "v = MyLib.addInts(k, 1)",
  }:
    let v = verdict(id, @[@[n(100001)]], folder, 9, 1.2345678)
    doAssert v.status == "fact" and v.detail == "1.235 s for 100000 calls",
      v.status & " " & v.detail
    doAssert verdict(id, @[@[n(100001)]], folder, 9, -86_398).detail ==
      "2.000 s for 100000 calls"
    for row in kitRows:
      if row.id == id:
        doAssert row.vba ==
          @[
            "mark = Timer", "For k = 1 To 100000", call, "Next", "mark = Timer - mark",
            "got = v",
          ], row.vba.join("; ")
  # The VBA-only function and the formula one differ only in the pragma.
  let accept =
    readFile(currentSourcePath().parentDir.parentDir / "examples/acceptance/accept.nim")
  doAssert "proc addLongs*(a, b: int32): int32 {.vbaExport.} =" in accept

func namesSaveProblem(text: string): string =
  ## Why a name that makes Excel wait could lose the results before it, or "". The names row
  ## must be the first the runner saves before, with the two timing rows run earlier.
  var arm, first, names, timed = 0
  for line in text.split("\r\n"):
    let s = line.strip
    if s.startsWith("Private Const FirstRisky As Long = "):
      first = parseInt(s.rsplit(' ', 1)[1])
    elif s.startsWith("Case "):
      arm = parseInt(s["Case ".len .. ^1])
    elif s == "v = Accept.excelNames()":
      names = arm
    elif s == "For k = 1 To 100000":
      timed = arm
  if first == 0 or names == 0 or timed == 0:
    "a row or the constant is missing"
  elif names < first:
    "the names row runs before the first save"
  elif names > first:
    "a row before the names row is already saved before"
  elif timed >= first:
    "a timing row is not before the first save"
  else:
    ""

block names_row_runs_after_a_save:
  # With `j-names` a safe row again (rows.nim), the first assertion fails.
  let problem = namesSaveProblem(renderRunner(kitRows))
  doAssert problem == "", problem
  var unsaved = kitRows
  for row in unsaved.mitems:
    if row.id == "j-names":
      row.kind = rkCheck
  doAssert namesSaveProblem(renderRunner(unsaved)) ==
    "the names row runs before the first save"

block unknown_names_row:
  # The row reports the names Excel does not know, with an exact count, cut to what a cell
  # holds, and never fails the run; as a risky row it also tells its own time. With the cut
  # removed, or made before that time is added (rows.nim), the length check fails; with
  # `ekUnknownNames` judged `ok`, the status check does.
  let some = verdict("j-names", @[@[n(2), n(453), t" abs log"]], folder, 7, 0)
  doAssert some.status == "fact" and
    some.detail == "2 of 453 names unknown to Excel: abs log; row 7.00 s",
    some.status & " " & some.detail
  doAssert verdict("j-names", @[@[n(0), n(453), t""]], folder, 0, 0).detail ==
    "0 of 453 names unknown to Excel; row 0.00 s"
  let long =
    verdict("j-names", @[@[n(9000), n(9000), t(repeat(" abc", 9000))]], folder, 0, 0)
  doAssert long.status == "fact" and long.detail.len == 32_767 and
    long.detail.startsWith("9000 of 9000 names unknown to Excel: abc abc") and
    long.detail.endsWith("..."), $long.detail.len
  let odd = verdict("j-names", @[@[n(1)]], folder, 0, 0)
  doAssert odd.status == "fact" and
    odd.detail == "got 1, want the unknown names; row 0.00 s", odd.detail
  # An error of the assignment, a value and another error all leave the name known: only
  # `#NAME?`, which `CStr` gives as "Error 2029", counts. Without the clear or the reset of
  # `res` (rows.nim) a refused formula would leave the name before it to be counted again.
  for row in kitRows:
    if row.id == "j-names":
      doAssert row.kind == rkRisky and row.budget == 120
      let at = row.vba.find("work.Range(\"Z1\").Formula2 = \"=\" & v(k) & \"()\"")
      doAssert at > 2 and
        row.vba[at - 2 .. at - 1] == @["work.Range(\"Z1\").ClearContents", "res = \"\""],
        row.vba.join("; ")
      doAssert row.vba[at + 2] == "If res = \"Error 2029\" Then", row.vba.join("; ")
      doAssert row.vba[^2] == "work.Range(\"Z1\").ClearContents", row.vba.join("; ")

func rowNamed(id: string): Row =
  for row in kitRows:
    if row.id == id:
      return row
  doAssert false, "no row " & id

block xlm_row_is_a_risky_fact:
  # The `j-xlm` row is risky and last, after z-swap, and never fails the run. It reports
  # three groups: refused on write, accepted and what the cell showed, and free. Saw fail
  # first: with its kind `rkCheck` (rows.nim) the kind check fails; with the cut at
  # `CellChars` removed from `verdict`, the length check fails; with `ekXlmNames` judged
  # `ok`, the status checks fail; with the row moved back before `z-special` (rows.nim) the
  # position check fails.
  let some = verdict(
    "j-xlm",
    @[
      @[
        n(2),
        n(119),
        t" step(1004) halt(1004)",
        t"refused",
        t"Error 2029",
        t" zoom(Error 2015)",
        n(123),
        n(1),
      ]
    ],
    folder,
    7,
    0,
  )
  doAssert some.status == "fact" and
    some.detail ==
    "refused on write: step(1004) " &
    "halt(1004); accepted, cell showed: zoom(Error 2015); 119 free (#NAME?); 2 refused, " &
    "1 accepted, of 123 Excel 4.0 macro function names in a cell; row 7.00 s",
    some.status & " " & some.detail
  # Without these checks a method that proves nothing would read as a finding. Saw fail
  # first: with `step` judged by the count of refused names alone, `freeStep` and
  # `acceptedStep` lost their message.
  let freeStep = verdict(
    "j-xlm",
    @[@[n(0), n(123), t"", t"Error 2029", t"Error 2029", t"", n(123), n(0)]],
    folder,
    0,
    0,
  )
  doAssert "step was not refused on the write (the cell showed Error 2029), so the method " &
    "proves nothing" in freeStep.detail, freeStep.detail
  let acceptedStep = verdict(
    "j-xlm",
    @[
      @[
        n(0),
        n(122),
        t"",
        t"Error 2015",
        t"Error 2029",
        t" step(Error 2015)",
        n(123),
        n(1),
      ]
    ],
    folder,
    0,
    0,
  )
  doAssert "step was not refused on the write (the cell showed Error 2015)" in
    acceptedStep.detail, acceptedStep.detail
  let noStep = verdict(
    "j-xlm",
    @[@[n(0), n(123), t"", t"absent", t"Error 2029", t"", n(123), n(0)]],
    folder,
    0,
    0,
  )
  doAssert "step is not in the list, so the method proves nothing" in noStep.detail,
    noStep.detail
  let goodStep = verdict(
    "j-xlm",
    @[@[n(1), n(122), t" step(1004)", t"refused", t"Error 2029", t"", n(123), n(0)]],
    folder,
    0,
    0,
  )
  doAssert "proves nothing" notin goodStep.detail, goodStep.detail
  let badProbe = verdict(
    "j-xlm",
    @[@[n(1), n(0), t" step(1004)", t"refused", t"refused", t"", n(1), n(0)]],
    folder,
    0,
    0,
  )
  doAssert "the made-up name nimvbaprobe was not free (#NAME?), so the method proves nothing" in
    badProbe.detail, badProbe.detail
  let long = verdict(
    "j-xlm",
    @[
      @[
        n(9000),
        n(0),
        t(repeat(" abc(1004)", 9000)),
        t"refused",
        t"Error 2029",
        t"",
        n(9000),
        n(0),
      ]
    ],
    folder,
    0,
    0,
  )
  doAssert long.status == "fact" and long.detail.len == 32_767 and
    long.detail.endsWith("..."), $long.detail.len
  let odd = verdict("j-xlm", @[@[n(1)]], folder, 0, 0)
  doAssert odd.status == "fact" and
    odd.detail == "got 1, want the refused names; row 0.00 s", odd.detail
  let row = rowNamed("j-xlm")
  doAssert row.kind == rkRisky and row.budget == 120
  # Last, after z-swap: every other result is in the table and saved before a formula can
  # block Excel; the first risky row, whose arm the runner saves before, is not this one.
  doAssert kitRows[^1].id == "j-xlm" and kitRows[^2].id == "z-swap"
  doAssert kitRows[0].kind == rkCheck and kitRows[^2].kind == rkRisky
  # Each write is read at once: after a clear of the cell and of `res`, `Err.Number` is
  # taken straight after the write and `Err` cleared before the next name. Saw fail first:
  # with the `xlmCode = Err.Number` line moved after the read of the cell, the position
  # check failed; with the `Err.Clear` after it removed, the next check failed.
  let at = row.vba.find("work.Range(\"Z1\").Formula2 = \"=\" & v(k) & \"()\"")
  doAssert at > 2 and
    row.vba[at - 2 .. at - 1] == @["work.Range(\"Z1\").ClearContents", "res = \"\""],
    row.vba.join("; ")
  doAssert row.vba[at + 1 .. at + 3] ==
    @["xlmCode = Err.Number", "Err.Clear", "If xlmCode <> 0 Then"], row.vba.join("; ")
  # The made-up name is written like the others, after a clear and a reset of `res`.
  let probe =
    row.vba.find("work.Range(\"Z1\").Formula2 = \"=\" & \"nimvbaprobe\" & \"()\"")
  doAssert probe > 2 and
    row.vba[probe - 2 .. probe - 1] ==
    @["work.Range(\"Z1\").ClearContents", "res = \"\""], row.vba.join("; ")
  doAssert row.vba[probe + 1 .. probe + 2] == @["xlmCode = Err.Number", "Err.Clear"]
  doAssert row.vba[^1].endsWith(
    "xlmStep, res, xlmShown, UBound(v) - LBound(v) + 1, " & "xlmAccepted)"
  )
  doAssert "v = Accept.xlmNames()" in row.vba
  # The row names no cell but its scratch cell. Saw fail first: with the dump of refused
  # names at column 27 and the clear of AA:AA (rows.nim), this failed on `Cells(` and on
  # `Range("AA:AA")`.
  for line in row.vba:
    doAssert "Cells(" notin line, line
    var i = 0
    while i < line.len:
      let at = line.find("Range(\"", i)
      if at < 0:
        break
      doAssert line.substr(at + "Range(\"".len).startsWith("Z1\""), line
      i = at + 1

func times(names: seq[string], name: string): int =
  for n in names:
    if n == name:
      inc result

block xlm_list:
  # The list is one tracked file, read by `xlmNames` of accept.nim: 123 names, `step` among
  # them, each a lower-case word the library refuses by neither rule, none twice. With a
  # name edited to `date` (a worksheet function) or `end` (a VBA keyword), or one dropped,
  # a check fails.
  let dir = currentSourcePath().parentDir.parentDir / "examples/acceptance"
  let list = readFile(dir / "xlmnames.txt").strip.splitLines
  doAssert list.len == 123, $list.len
  doAssert "step" in list
  for name in list:
    doAssert name.len > 0 and name == name.toLowerAscii and
      name.allCharsInSet(IdentChars), name
    doAssert not isVbaKeyword(name), name & " is a VBA keyword"
    doAssert not isExcelFunction(name), name & " is an Excel worksheet function"
    doAssert times(list, name) == 1, name & " is listed twice"
  let accept = readFile(dir / "accept.nim")
  doAssert "staticRead(\"xlmnames.txt\")" in accept
  doAssert "proc xlmNames*(): seq[string] {.vbaExport.} =" in accept

const freedWords = ["alias", "error", "lib", "ptrsafe", "step"]
  ## The words Excel accepts as names although the generated module uses them itself.

func wordProcs(source: string): seq[tuple[name, param, mark: string]] =
  ## Every `proc <word>*(<param>: int32): int32 {.<mark>.} =` of `source` whose name is one
  ## of the freed words.
  for line in source.splitLines:
    if line.startsWith("proc ") and "*(" in line and ": int32): int32 {." in line:
      let name = line["proc ".len ..< line.find("*(")]
      if name in freedWords:
        let open = line.find("*(") + 2
        let param = line[open ..< line.find(':', open)]
        let pragma = line.find("{.") + 2
        result.add (name, param, line[pragma ..< line.find(".}", pragma)])

block freed_words_name_functions_and_parameters:
  # Each of the five words names one Accept function and another one's parameter; all five
  # are marked for VBA only. b-words calls all five from the macro. Saw fail first: with
  # `lib`'s parameter renamed `x` (accept.nim), the parameter check failed.
  let accept =
    readFile(currentSourcePath().parentDir.parentDir / "examples/acceptance/accept.nim")
  let procs = wordProcs(accept)
  var names, params: seq[string]
  for p in procs:
    names.add p.name
    params.add p.param
    doAssert p.param != p.name and p.param in freedWords, p.name & "(" & p.param & ")"
    doAssert p.mark == "vbaExport", p.name & ": " & p.mark
  for word in freedWords:
    doAssert times(names, word) == 1,
      word & " names " & $times(names, word) & " functions"
    doAssert times(params, word) == 1,
      word & " names " & $times(params, word) & " parameters"
  doAssert not isExcelFunction("step")
  var row = false
  for r in kitRows:
    if r.id == "b-words":
      row = r.kind == rkCheck and r.vba.len == 1
      for word in freedWords:
        row = row and ("Accept." & word & "(1)") in r.vba[0]
  doAssert row, "b-words does not call each of the five words from the macro"

block readme_tells_the_new_rows:
  # The kit's README says what each of these rows tells, and each is a row. With the section
  # removed from README.md, this block fails.
  let readme =
    readFile(currentSourcePath().parentDir.parentDir / "examples/acceptance/README.md")
  for id in [
    "c-greet", "b-greet", "j-time-vba", "j-time-formula", "j-names", "j-xlm", "b-words",
    "c-build", "z-swap-first", "z-swap-cell", "z-freed", "g-err",
  ]:
    var row = false
    for r in kitRows:
      if r.id == id:
        row = true
    doAssert row, "no row " & id
    doAssert id & ":" in readme or "; " & id in readme,
      "README.md says nothing of " & id

block used_folder:
  # A second run in a folder used before loads the `next` build (the unload
  # swap left it there), so a-place fails and says to take a fresh copy. Removing the
  # `next` check in placeVerdict (rows.nim) fails this block.
  var got = plants[0].good
  got[0][5] = t"next"
  let v = verdict("a-place", got, folder, 0, 0)
  doAssert v.status == "FAIL" and
    v.detail == "this folder was used before: take a fresh copy", v.detail
  doAssert verdict("a-place", plants[0].good, folder, 0, 0).status == "ok"
  got[0][5] = t"second" # any text but `first` is a FAIL, not only `next`
  let other = verdict("a-place", got, folder, 0, 0)
  doAssert other.status == "FAIL" and
    other.detail == "got version \"second\", want \"first\"", other.detail

block midnight:
  # Timer restarts at midnight: 23:59:55 to 00:00:10 reads -86385 seconds, which is 15.
  let v = verdict("z-return", digest("z-return", "0", ""), folder, -86_380, -86_385)
  doAssert v.status == "FAIL" and v.detail == "slow: 15.00 s, limit 10.00 s; row 20.00 s",
    v.detail

block one_drive:
  # D34: a workbook whose folder is a web address finds the DLL under a OneDrive folder.
  let web = "https://d.docs.live.net/0123/Docs"
  let got = @[
    @[
      t"16.0",
      t"Windows",
      t(web),
      t("C:\\Users\\me\\OneDrive\\Docs\\Accept.dll"),
      t"commit abc",
      t"first",
    ]
  ]
  let found = verdict("a-place", got, web, 0, 0, ["C:\\Users\\me\\OneDrive\\"])
  doAssert found.status == "ok" and found.detail.startsWith("OneDrive: found C:\\Users"),
    found.detail
  let near = verdict("a-place", got, web, 0, 0, ["C:\\Users\\me\\One"])
  doAssert near.status == "FAIL" and
    near.detail.startsWith(
      "OneDrive: C:\\Users\\me\\OneDrive" & "\\Docs\\Accept.dll is in no OneDrive folder"
    ), near.detail
  doAssert verdict("a-place", got, web, 0, 0).status == "FAIL"

block unknown_row:
  let v = verdict("b-nothing", @[@[n(1)]], folder, 0, 0)
  doAssert v.status == "FAIL" and v.detail == "no row named b-nothing"

func writesFormulaIntoS(vba: seq[string]): bool =
  ## True when a line of `vba` writes a formula into column S, the Text-formatted column.
  for line in vba:
    if line.startsWith("work.Range(\"S1") and "Formula2" in line:
      return true

block texts_are_values:
  # S1:S14 is Text-formatted, and a formula written into a Text cell stays
  # literal text, so the texts are written as values. Writing `Formula2 = "=texts()"` into
  # S1 again (rows.nim, f-text) fails this block. Removing `writesFormulaIntoS`'s check
  # (returns false) fails it too, on the planted line.
  var textRow: Row
  for row in kitRows:
    if row.id == "f-text":
      textRow = row
  doAssert "work.Range(\"S1:S14\").NumberFormat = \"@\"" in textRow.vba,
    textRow.vba.join("; ")
  doAssert "work.Range(\"S1:S14\").Value2 = Accept.texts()" in textRow.vba,
    textRow.vba.join("; ")
  doAssert not writesFormulaIntoS(textRow.vba), textRow.vba.join("; ")
  doAssert writesFormulaIntoS(@["work.Range(\"S1\").Formula2 = \"=texts()\""])

block template_adds_the_sheet:
  # On the fallback path a new workbook has one sheet, so the runner adds the
  # second before it binds `work`; `work` is `As Object`, so a property an older Excel lacks
  # fails one row, not the compile. Removing the add (kit.nim) fails the order check; putting
  # back `As Worksheet` fails the declaration check.
  let text = renderRunner(kitRows)
  let add = text.find(
    "If ThisWorkbook.Worksheets.Count < 2 Then\r\n" &
      "        ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(1)\r\n    End If\r\n"
  )
  let setWork = text.find("Set work = ThisWorkbook.Worksheets(2)")
  doAssert add >= 0 and setWork > add,
    "the second sheet is not added before work is bound"
  doAssert "Private work As Object\r\n" in text
  doAssert "Private work As Worksheet" notin text

block big_digest:
  # The 200,000 x 96 table: corners as literals, then one planted wrong cell.
  doAssert bigValue(1, 1) == 101 and bigValue(200_000, 96) == 20_000_096
  var big = newSeq[seq[float64]](BigRows)
  for r in 0 ..< BigRows:
    big[r] = newSeq[float64](BigColumns)
    var sum = 0.0
    for c in 0 ..< BigColumns:
      big[r][c] = float64((r + 1) * 100 + c + 1)
      sum += big[r][c]
    for c in 0 ..< BigColumns:
      big[r][c] = big[r][c] / sum
  doAssert big[0][0] == 101 / 14256
  doAssert digestOf("z-writeback", big) == @["digest", "z-writeback", "0", ""]
  big[4][1] = 1
  doAssert digestOf("z-writeback", big) ==
    @["digest", "z-writeback", "1", "row 5, column 2: got 1, want " & $(502 / 52656)]
  doAssert digestOf("z-read", big)[2] == $(BigRows * BigColumns)
  big.setLen(3)
  doAssert digestOf("z-read", big) ==
    @["digest", "z-read", "-1", "shape: got 3 x 96, want 200000 x 96"]
  doAssert digestOf("b-add", big)[3] == "no digest row named b-add"

block order_and_budgets:
  # Check 2: unique plain ids; the risky rows last, each with a budget; z-swap the last of
  # the swap rows, after the row that swaps the DLL and makes the first call; the fact row
  # j-xlm, which may block Excel, runs last, after z-swap.
  var seen: seq[string]
  var risky = false
  for row in kitRows:
    doAssert row.id notin seen, "two rows named " & row.id
    seen.add row.id
    doAssert row.id.len > 0 and row.id.allCharsInSet({'a' .. 'z', '0' .. '9', '-'}),
      row.id
    if row.kind == rkRisky:
      risky = true
      doAssert row.budget > 0, row.id & " has no budget"
    else:
      doAssert not risky, row.id & " comes after a risky row"
      doAssert row.budget == 0, row.id & " is not risky but has a budget"
    doAssert row.vba.len > 0, row.id & " has no body"
    for line in row.vba:
      doAssert line.allCharsInSet({' ' .. '~'}),
        row.id & ": not printable ASCII: " & line
  doAssert risky, "no risky row"
  var last: seq[string]
  for row in kitRows[^5 .. ^2]:
    last.add row.id
  doAssert last == @["z-swap-first", "z-swap-cell", "z-freed", "z-swap"],
    last.join(", ")
  doAssert kitRows[0].kind == rkCheck
  doAssert kitRows[^6].id == "z-loop" and kitRows[^7].id == "z-cost" and
    kitRows[^8].id == "z-close"
  doAssert kitRows.len == 56 and kitRows[41].id == "z-special" and
    kitRows[42].id == "z-make"

block specials_are_judged:
  # NaN and both infinities, written into W1:Y1 and returned to a formula in W2:Y2, must
  # each show `#NUM!`: a number in any of the six cells fails the row. z-special stays the
  # first risky row, before z-make, with its budget. With z-special back to a fact row
  # (rows.nim) the planted number is not a FAIL; with the formula line removed, the line
  # check fails.
  for r in 1 .. 2:
    for c in 1 .. 3:
      let v = verdict("z-special", specialCells.changed(r, c, n(1)), folder, 0, 0)
      doAssert v.status == "FAIL" and
        v.detail.startsWith("row " & $r & ", column " & $c & ": got 1, want #NUM!"),
        v.status & " " & v.detail
  doAssert verdict("z-special", specialCells[0 .. 0], folder, 0, 0).status == "FAIL"
  let row = kitRows[41]
  doAssert row.id == "z-special" and row.kind == rkRisky and row.budget == 30
  doAssert row.vba ==
    @[
      "MyLib_Put work.Range(\"W1\"), Accept.specials()",
      "work.Range(\"W2\").Formula2 = \"=specials()\"",
      "got = work.Range(\"W1:Y2\").Value2",
    ], row.vba.join("; ")

const nameTrap = [
  "For k = LBound(v) To UBound(v)", "work.Range(\"Z1\").ClearContents", "res = \"\"",
  "work.Range(\"Z1\").Formula2 = \"=\" & v(k) & \"()\"",
  "res = CStr(work.Range(\"Z1\").Value2)", "If res = \"Error 2029\" Then",
  "unknownCount = unknownCount + 1", "unknownNames = unknownNames & \" \" & v(k)",
  "End If", "Next",
]
  ## One place a row may trap an error: the loop of the names row, between the two error
  ## statements.

const errTrap = [
  "On Error Resume Next", "v = 1 / k", "v = Accept.addLongs(1, 2)", "got = Err.Number",
  "Err.Clear", "On Error GoTo Failed",
] ## The other place: g-err's division by zero and the library call after it.

block err_after_a_call_is_a_fact:
  # g-err divides by zero under `On Error Resume Next`, calls a kit export and records
  # `Err.Number`: a fact whatever it is, and its detail says which. Saw fail first: with
  # g-err's verdict made `ok` on 0 and `FAIL` otherwise (rows.nim), the good plant read `ok`.
  doAssert rowNamed("g-err").vba == @["k = 0"] & @errTrap,
    rowNamed("g-err").vba.join("; ")
  doAssert rowNamed("g-err").kind == rkCheck
  for (got, says) in [
    (
      @[@[n(0)]],
      "Err.Number after a library call that followed error 11: 0; the call cleared Err",
    ),
    (@[@[t"ERROR 13 VBAProject: Type mismatch"]], "ERROR 13 VBAProject: Type mismatch"),
    (@[@[t"0"]], "got \"0\", want Err.Number"),
  ]:
    let v = verdict("g-err", got, folder, 0, 0)
    doAssert v.status == "fact" and v.detail == says, v.status & " " & v.detail

block swap_rows:
  # z-swap-first unloads, copies AcceptNext.dll over Accept.dll and judges the first call:
  # `next`, and an error is a FAIL with its number and text. z-swap-cell recalculates the
  # `build` cell c-build wrote before the swap; z-freed frees the DLL without Accept_Unload
  # and judges the call that binds again; z-swap calls once more. Saw fail first: with
  # z-swap-first's expectation made a fact (`ekSeconds`), its good plant was not `ok`; with
  # z-freed not checking that the DLL is gone (rows.nim), the `still loaded` plant was `ok`.
  let first = rowNamed("z-swap-first")
  doAssert first.vba ==
    @[
      "Accept_Unload",
      "FileCopy ThisWorkbook.Path & \"\\AcceptNext.dll\", ThisWorkbook.Path & \"\\Accept.dll\"",
      "got = Accept.version()",
    ], first.vba.join("; ")
  doAssert kitRows[^2].vba == @["got = Accept.version()"], kitRows[^2].vba.join("; ")
  for id in ["z-swap-first", "z-swap"]:
    let old = verdict(id, @[@[t"first"]], folder, 0, 0)
    doAssert old.status == "FAIL" and old.detail.startsWith(
      "the old DLL is still bound"
    ), id & ": " & old.detail
    let raised = @[@[t"ERROR 453 VBAProject: Can't find DLL entry point"]]
    let v = verdict(id, raised, folder, 0, 0)
    doAssert v.status == "FAIL" and v.detail == raised[0][0].text & "; row 0.00 s",
      v.detail
  # The cell is written before the first risky row and read again after the swap.
  let build = rowNamed("c-build")
  doAssert build.kind == rkCheck and
    build.vba[0] == "work.Range(\"AA1\").Formula2 = \"=build()\""
  doAssert rowNamed("z-swap-cell").vba ==
    @[
      "v = work.Range(\"AA1\").Value2", "Application.CalculateFull",
      "got = Array(v, work.Range(\"AA1\").Value2)",
    ]
  let cell = verdict("z-swap-cell", @[@[t"first", t"next"]], folder, 0, 0)
  doAssert cell.status == "ok" and
    cell.detail == "before the recalculation the cell showed \"first\"; row 0.00 s",
    cell.detail
  let cellBad = [
    (
      @[@[t"first", err(valueCode)]],
      "after the recalculation: got #VALUE!, want \"next\"",
    ),
    (@[@[t"next"]], "shape: got \"next\", want 1 x 2"),
    (@[@[t(excel1004)]], excel1004),
  ]
  for (got, says) in cellBad:
    let v = verdict("z-swap-cell", got, folder, 0, 0)
    doAssert v.status == "FAIL" and v.detail.startsWith(says), v.detail
  # z-freed: no Accept_Unload, its own Declares, and the call after the frees.
  let freed = rowNamed("z-freed")
  doAssert "Accept_Unload" notin freed.vba and
    freed.vba[^2 .. ^1] == @[
      "v = Accept.version()", "got = Array(frees, handle = 0, v)"
    ], freed.vba.join("; ")
  let ok = verdict("z-freed", @[@[n(10), b(true), t"next"]], folder, 0, 0)
  doAssert ok.status == "ok" and
    ok.detail == "gone after 10 calls of FreeLibrary; bound again; row 0.00 s",
    ok.detail
  let freedBad = [
    (@[@[n(1000), b(false), t"next"]], "Accept.dll is still loaded after 1000 frees"),
    (@[@[n(0), b(true), t"next"]], "Accept.dll was not loaded: nothing was freed"),
    (replaced, replaced[0][0].text),
    (@[@[n(1), n(0), t"next"]], "got a table of 1 x 3, want the frees"),
  ]
  for (got, says) in freedBad:
    let v = verdict("z-freed", got, folder, 0, 0)
    doAssert v.status == "FAIL" and v.detail.startsWith(says), v.detail

# ---------------------------------------------------------------------------
# The rendered runner
# ---------------------------------------------------------------------------

const
  libraryModules = ["Accept", "MyLib", "Gone", "Bits", "Stale"]
  builtins = [
    "Left", "Array", "Application", "ThisWorkbook", "Union", "ChrW", "TypeName",
    "UBound", "Timer", "Workbooks", "Empty", "False", "Nothing", "True", "ReDim", "Set",
    "FileCopy", "To", "Err", "For", "Next", "If", "Then", "End", "LBound", "CStr",
    "StrPtr", "MeasureScale",
  ]
  bodyVars = [
    "GetModuleHandleW", "FreeLibrary", "got", "work", "v", "res", "dd", "ll", "bigBook",
    "bigSheet", "bigData", "mark", "k", "unknownCount", "unknownNames", "xlmRefused",
    "xlmFree", "xlmNames", "xlmStep", "xlmAccepted", "xlmShown", "xlmCode", "dllName",
    "handle", "frees",
  ]
  forbidden = ["On Error", "GoTo", "Exit", "Dim", "MsgBox", "End"]

func stripStrings(line: string): string =
  var i = 0
  while i < line.len:
    if line[i] == '"':
      result.add "\"\""
      inc i
      while i < line.len:
        if line[i] == '"':
          inc i
          if i < line.len and line[i] == '"':
            inc i
          else:
            break
        else:
          inc i
    else:
      result.add line[i]
      inc i

func hasWord(s, word: string): bool =
  var at = 0
  while at + word.len <= s.len:
    if s[at ..< at + word.len] == word:
      let before = at == 0 or s[at - 1] notin IdentChars
      let after = at + word.len == s.len or s[at + word.len] notin IdentChars
      if before and after:
        return true
    inc at

func formOf(line: string): string =
  let s = stripStrings(line).strip
  if s == "Accept_Unload":
    return "unload"
  if s == "Application.CalculateFull":
    return "calculate"
  if s.startsWith("FileCopy "):
    return "filecopy"
  if s.startsWith("ReDim "):
    return "redim"
  if s.startsWith("For ") and " = " in s and " To " in s:
    return "for"
  if s == "Next":
    return "next"
  if s.startsWith("If ") and s.endsWith(" Then"):
    return "if"
  if s == "End If":
    return "endif"
  if s.endsWith(".ClearContents"):
    return "clear"
  if s.startsWith("MyLib_Put "):
    return "put"
  if s == "bigBook.Close False":
    return "close"
  if s.startsWith("Set ") and " = " in s:
    return "set"
  let eq = s.find(" = ")
  if eq > 0:
    let left = s[0 ..< eq]
    if '(' in left and '.' notin left:
      return "element"
    if '.' in left:
      return "prop"
    if left.allCharsInSet(IdentChars):
      return "assign"
  for m in libraryModules:
    if s.startsWith(m & ".") and " = " notin s:
      return "call"
  ""

func variablesOf(line: string): seq[string] =
  let s = stripStrings(line)
  var i = 0
  var prev = ""
  while i < s.len:
    if s[i] in Whitespace:
      inc i
    elif s[i] in IdentStartChars:
      let start = i
      while i < s.len and s[i] in IdentChars:
        inc i
      let name = s[start ..< i]
      var j = i
      while j < s.len and s[j] in Whitespace:
        inc j
      let dotted = j < s.len and s[j] == '.'
      var call = name in ["Accept_Unload", "MyLib_Put"]
      for m in libraryModules:
        if name.startsWith(m & "_"):
          call = true
      if prev != "." and name notin builtins and not (dotted and name in libraryModules) and
          not call:
        result.add name
      prev = name
    elif s[i] == '&' and i + 1 < s.len and s[i + 1] in {'H', 'h'}:
      i += 2
      while i < s.len and s[i] in HexDigits:
        inc i
      prev = "&"
    elif s[i] in Digits:
      while i < s.len and s[i] in Digits + {'.', 'E', 'e', '#', '+', '-'}:
        inc i
      prev = "0"
    else:
      prev = $s[i]
      inc i

func bodyLines(text: string): seq[string] =
  var on = false
  for line in text.split("\r\n"):
    let s = line.strip
    if s == "Select Case i":
      on = true
    elif s == "End Select":
      break
    elif on and s.len > 0 and not s.startsWith("Case "):
      result.add s

func declarations(text: string): seq[string] =
  for line in text.split("\r\n"):
    let s = line.strip
    if s.startsWith("Public Sub") or s.startsWith("Private Sub") or
        s.startsWith("Public Function") or s.startsWith("Private Function"):
      break
    if s.startsWith("Private ") and not s.startsWith("Private Const "):
      var rest = s["Private ".len .. ^1]
      rest.removePrefix("Declare PtrSafe Function ")
      var cut = rest.len
      for i, c in rest:
        if c notin IdentChars:
          cut = i
          break
      if cut > 0:
        result.add rest[0 ..< cut]

func basProblems(text: string): seq[string] =
  for i, c in text:
    if ord(c) > 127:
      return @["not ASCII at byte " & $i]
  var i = 0
  while i < text.len:
    if text[i] == '\n' and (i == 0 or text[i - 1] != '\r'):
      return @["LF line end"]
    if text[i] == '\r' and (i + 1 >= text.len or text[i + 1] != '\n'):
      return @["CR without LF"]
    inc i
  if not text.endsWith("\r\n"):
    result.add "does not end with CRLF"
  let split = text.split("\r\n")
  let physical =
    if split.len > 0 and split[^1].len == 0:
      split[0 ..< ^1]
    else:
      split
  if physical.len == 0 or physical[0] != "Attribute VB_Name = \"Acceptance\"":
    result.add "Attribute VB_Name is not first"
  var cont = 0
  for n, line in physical:
    if line.len > 1023:
      result.add "line " & $(n + 1) & " is " & $line.len & " characters"
    if line.endsWith(" _"):
      inc cont
      if cont > 24:
        result.add "more than 24 continuations"
    else:
      cont = 0

func untrapped(lines: seq[string]): seq[string] =
  ## `lines` without the error statements of the three allowed traps, `errTrap` and the ones
  ## around `nameTrap` and around the loop and probe of `j-xlm`.
  let names = @["On Error Resume Next"] & @nameTrap & @["On Error GoTo Failed"]
  let xlm = rowNamed("j-xlm").vba
  let from0 = xlm.find("On Error Resume Next")
  let to0 = xlm.find("On Error GoTo Failed")
  # Saw fail first: with `On Error GoTo Failed` taken out of the j-xlm row, this failed
  # with "j-xlm lost its trap".
  doAssert from0 >= 0 and to0 > from0, "j-xlm lost its trap"
  let xlmLines = xlm[from0 .. to0]
  var i = 0
  while i < lines.len:
    if i + xlmLines.len <= lines.len and lines[i ..< i + xlmLines.len] == xlmLines:
      for line in xlmLines[1 .. ^2]:
        if line != "Err.Clear":
          result.add line
      i += xlmLines.len
    elif i + errTrap.len <= lines.len and lines[i ..< i + errTrap.len] == errTrap:
      result.add lines[i + 1 .. i + errTrap.len - 3]
      i += errTrap.len
    elif i + names.len <= lines.len and lines[i ..< i + names.len] == names:
      result.add nameTrap
      i += names.len
    else:
      result.add lines[i]
      inc i

func swapOrderProblem(text: string): string =
  ## Why the outcome of a call after the swap could be lost to a hang or crash in a later
  ## one, or "". The swap and its first call sit in one arm, every later call of `version`
  ## in an arm of its own, and the runner must write each row's verdict to the table after
  ## running it and save before running a risky one.
  var arm, swapArm = 0
  var calls: seq[int]
  var loop: seq[string]
  for line in text.split("\r\n"):
    let s = line.strip
    if s.startsWith("Case "):
      arm = parseInt(s["Case ".len .. ^1])
    elif s == "Accept_Unload":
      swapArm = arm
    elif s.endsWith(" = Accept.version()"):
      if swapArm > 0:
        calls.add arm
    elif s in [
      "ThisWorkbook.Save", "RunRow i, got",
      "table.Cells(i + 1, 2).Resize(1, 2).Value2 = pair",
    ]:
      loop.add s
  var twice = false
  for i in 1 ..< calls.len:
    if calls[i] == calls[i - 1]:
      twice = true
  if swapArm == 0:
    "the swap is missing"
  elif calls.len < 2 or calls[0] != swapArm:
    "the first call is not in the swap's arm"
  elif twice:
    "two calls in one arm"
  elif loop !=
      @[
        "ThisWorkbook.Save", "RunRow i, got",
        "table.Cells(i + 1, 2).Resize(1, 2).Value2 = pair", "ThisWorkbook.Save",
      ]:
    "the runner does not save, run, then write each row"
  else:
    ""

func structureProblems(text: string): seq[string] =
  var sel, ifs, fors = 0
  for name in keywordNames(text):
    result.add name & " is a VBA keyword"
  for line in text.split("\r\n"):
    let s = stripStrings(line).strip
    if s.startsWith("Select Case"):
      inc sel
    elif s == "End Select":
      dec sel
      if sel < 0:
        result.add "End Select without Select Case"
    elif s.startsWith("If "):
      inc ifs
    elif s == "End If":
      dec ifs
      if ifs < 0:
        result.add "End If without If"
    elif s.startsWith("For "):
      inc fors
    elif s == "Next" or s.startsWith("Next "):
      dec fors
      if fors < 0:
        result.add "Next without For"
  if sel != 0:
    result.add "Select Case not balanced"
  if ifs != 0:
    result.add "If not balanced"
  if fors != 0:
    result.add "For not balanced"
  let body = untrapped(bodyLines(text))
  for line in body:
    if formOf(line).len == 0:
      result.add "not an allowed statement: " & line
    let bare = stripStrings(line)
    for word in forbidden:
      if hasWord(bare, word) and bare != "End If":
        result.add "forbidden " & word & " in " & line
  let decls = declarations(text)
  var used: seq[string]
  for line in body:
    for name in variablesOf(line):
      if name notin used:
        used.add name
  for name in used:
    if times(decls, name) != 1:
      result.add name & " declared " & $times(decls, name) & " times"
  for name in decls:
    if times(decls, name) != 1:
      result.add name & " declared " & $times(decls, name) & " times"

block loop_runner:
  let runner = renderRunner(kitRows)
  let start = runner.find("Private Function MeasureScale()")
  doAssert start >= 0, "z-loop runner missing MeasureScale"
  var pos = start
  for statement in [
    "Const rows As Long = 20000, columns As Long = 96, cellRows As Long = 2000",
    "Dim vbaScaled() As Double, dllScaled As Variant",
    "Dim vbaMedians() As Double, dllMedians As Variant",
    "updating = Application.ScreenUpdating", "calculation = Application.Calculation",
    "Application.ScreenUpdating = False",
    "Application.Calculation = xlCalculationManual",
    "Set scratch = Workbooks.Add(xlWBATWorksheet)",
    "Set target = scratch.Worksheets(1).Range(\"A1\").Resize(rows, columns)",
    "Randomize 1", "target.Value2 = seed", "data = target.Value2",
    "Loop While elapsed < 0.5", "\"read 20000 x 96\"", "vbaScaled(r, c) = value * 3#",
    "\"times 3 VBA 20000 x 96\"", "dllScaled = MyLib.scaleBy(data, 3#)",
    "\"times 3 DLL 20000 x 96\"",
    "If UBound(dllScaled, 1) <> rows Or UBound(dllScaled, 2) <> columns Then",
    "If dllScaled(r, c) <> vbaScaled(r, c) Then", "\"FAIL: times 3 differs",
    "target.Value2 = dllScaled", "\"write 20000 x 96\"", "If sorted(k) <= value Then",
    "sorted(k + 1) = value", "vbaMedians(r, 1) =", "\"median VBA 20000 x 96\"",
    "dllMedians = Accept.rowMedians(data)", "\"median DLL 20000 x 96\"",
    "If UBound(dllMedians, 1) <> rows Or UBound(dllMedians, 2) <> 1 Then",
    "If dllMedians(r, 1) <> vbaMedians(r, 1) Then", "\"FAIL: median differs",
    ".Value2 = dllMedians", "\"write 20000 x 1\"", "target.Value2 = seed",
    "value = target.Cells(r, c).Value2", "target.Cells(r, c).Value2 = value * 3#",
    "\"cell by cell 2000 x 96\"", "Cleanup:", "If Not scratch Is Nothing Then",
    "scratch.Close False", "Application.Calculation = calculation",
    "Application.ScreenUpdating = updating", "Resume Cleanup",
    "ScalePart = label & \"=\" & Trim$(Str$(elapsed / passes)) & \", passes=\" & passes",
    "ScaleElapsed = Timer - started", "If ScaleElapsed < 0 Then",
    "ScaleElapsed = ScaleElapsed + 86400#",
  ]:
    let at = runner.find(statement, pos)
    doAssert at >= 0, "z-loop runner lost " & statement
    pos = at + statement.len

func goldenDiff(text, want: string): string =
  if text == want:
    return ""
  let got = text.splitLines
  let lines = want.splitLines
  for i in 0 ..< max(got.len, lines.len):
    let a =
      if i < got.len:
        got[i]
      else:
        "<end>"
    let b =
      if i < lines.len:
        lines[i]
      else:
        "<end>"
    if a != b:
      return "line " & $(i + 1) & ": got '" & a & "', golden '" & b & "'"
  "differs in line ends"

block each_call_after_the_swap_is_on_the_sheet_before_the_next:
  # With z-swap's call added to z-swap-first, or the first call taken out of it (rows.nim),
  # the first assertion fails.
  let text = renderRunner(kitRows)
  doAssert swapOrderProblem(text) == "", swapOrderProblem(text)
  var joined = kitRows
  joined[^5].vba.add "got = Accept.version()"
  doAssert swapOrderProblem(renderRunner(joined)) == "two calls in one arm"
  var callLess = kitRows
  callLess[^5].vba.setLen(2)
  doAssert swapOrderProblem(renderRunner(callLess)) ==
    "the first call is not in the swap's arm"
  doAssert swapOrderProblem(text.replace("            ThisWorkbook.Save\r\n", "")) ==
    "the runner does not save, run, then write each row"

func procedureOf(text, header: string): seq[string] =
  ## The lines of the procedure of `text` that starts with `header`, its `End` line included.
  var on = false
  for line in text.split("\r\n"):
    if line.startsWith(header):
      on = true
    if on:
      result.add line
      if line.startsWith("End Function") or line.startsWith("End Sub"):
        break

func judgeProblem(text: string): string =
  ## Why a row whose `check` raised could lose what `got` held, or "". Judge's handler
  ## reads `Err` into `failure` before it calls `Shown`, whose own error handling clears
  ## `Err`, and gives both; `Shown` shows a list and a table and stops at 200 characters.
  ## `Piece` names an Excel error value before its `Else`, which raises on one.
  let judge = procedureOf(text, "Private Function Judge(")
  let shown = procedureOf(text, "Private Function Shown(")
  let piece = procedureOf(text, "Private Function Piece(")
  let failed = judge.find("Failed:")
  let read = judge.find(
    "    failure = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description"
  )
  let kept =
    judge.find("    Judge = Array(\"NO VERDICT\", failure & \"; got \" & Shown(got))")
  let isError = piece.find("    ElseIf IsError(x) Then")
  let pieceElse = piece.find("    Else")
  if failed < 0 or read < failed or kept < read:
    "Judge does not keep the error and got"
  elif shown.len == 0:
    "no Shown"
  elif "                s = s & Piece(value(r, c))" notin shown or
      "            s = s & Piece(value(r))" notin shown:
    "Shown does not show a table and a list"
  elif shown.find("        s = Left$(s, 197) & \"...\"") < 0 or
      shown.find("Unshown:") < shown.find("    Shown = s"):
    "Shown is not cut at 200"
  elif isError < 0 or pieceElse < 0 or isError > pieceElse:
    "Piece does not show an error value"
  else:
    ""

block judge_keeps_what_got_held:
  # A row whose `check` raises reads NO VERDICT, the error, and `got` as one line of text.
  # An Excel error value is named, not lost when `CStr` raises.
  # Saw fail first: with Judge's handler back to the error alone (kit.nim), the first
  # assertion failed. With Piece's `ElseIf IsError` absent, it failed with
  # "Piece does not show an error value".
  let text = renderRunner(kitRows)
  doAssert judgeProblem(text) == "", judgeProblem(text)
  let late = text.replace(
    "    failure = \"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & " &
      "Err.Description\r\n    Judge = Array(\"NO VERDICT\", failure & \"; got \" & Shown(got))",
    "    Judge = Array(\"NO VERDICT\", failure & \"; got \" & Shown(got))\r\n    failure = " &
      "\"ERROR \" & Err.Number & \" \" & Err.Source & \": \" & Err.Description",
  )
  doAssert late != text and judgeProblem(late) == "Judge does not keep the error and got"
  doAssert judgeProblem(text.replace("        s = Left$(s, 197) & \"...\"\r\n", "")) ==
    "Shown is not cut at 200"
  doAssert judgeProblem(text.replace("Piece(value(r, c))", "Piece(value(r))")) ==
    "Shown does not show a table and a list"
  let barePiece = text.replace("    ElseIf IsError(x) Then\r\n", "")
  doAssert barePiece != text and
    judgeProblem(barePiece) == "Piece does not show an error value",
    judgeProblem(barePiece)
  let lateError = text.replace(
    "    ElseIf IsError(x) Then\r\n        Piece = ErrorText(x)\r\n    Else\r\n" &
      "        Piece = CStr(x)",
    "    Else\r\n        Piece = CStr(x)\r\n    ElseIf IsError(x) Then\r\n" &
      "        Piece = ErrorText(x)",
  )
  doAssert lateError != text and
    judgeProblem(lateError) == "Piece does not show an error value",
    judgeProblem(lateError)
  let errorText = procedureOf(text, "Private Function ErrorText(")
  doAssert "    On Error Resume Next" in errorText, "no On Error Resume Next"
  doAssert "    ErrorText = \"<Error \" & CLng(x) & \">\"" in errorText
  doAssert "    If Err.Number <> 0 Then" in errorText, "no fallback when CLng raises"
  doAssert "        ErrorText = \"<Error>\"" in errorText

block runner:
  # Checks 3, 4 and 5. A planted defect must be rejected, so removing the guard fails here.
  let text = renderRunner(kitRows)
  doAssert basProblems(text).len == 0, basProblems(text).join("; ")
  doAssert "LF line end" in basProblems(text.replace("\r\n", "\n")).join("; ")
  doAssert "CR without LF" in basProblems(text.replace("\r\n", "\r")).join("; ")
  doAssert "does not end with CRLF" in basProblems(text[0 .. ^3]).join("; ")
  doAssert "ASCII" in basProblems(text.replace("Row", "Röw")).join("; ")
  doAssert "VB_Name" in basProblems("Option Explicit\r\n").join("; ")
  doAssert "characters" in basProblems(text & repeat('x', 1024) & "\r\n").join("; ")
  var continued = "Attribute VB_Name = \"Acceptance\"\r\n"
  for i in 1 .. 25:
    continued.add "x _\r\n"
  continued.add "x\r\n"
  doAssert "continuations" in basProblems(continued).join("; ")
  doAssert structureProblems(text).len == 0, structureProblems(text).join("; ")
  doAssert "End If without If" in structureProblems(text & "    End If\r\n").join("; ")
  doAssert "End Select without Select Case" in
    structureProblems(text & "    End Select\r\n").join("; ")
  doAssert "Select Case not balanced" in
    structureProblems(text.replace("    End Select\r\n", "")).join("; ")
  doAssert "If not balanced" in
    structureProblems(text.replace("    End If\r\n", "")).join("; ")
  let bare = text.replace("got = MyLib.addInts(3, 4)", "Debug.Print 1")
  doAssert "not an allowed statement" in structureProblems(bare).join("; ")
  let swallowed = text.replace("got = MyLib.addInts(3, 4)", "On Error Resume Next")
  doAssert "forbidden On Error" in structureProblems(swallowed).join("; ")
  # A trap that does not end with the handler restored is not the allowed one.
  let open = text.replace("            On Error GoTo Failed\r\n", "")
  doAssert "forbidden On Error" in structureProblems(open).join("; ")
  let extra = text.replace("got = MyLib.addInts(3, 4)", "extra = 1")
  doAssert "extra declared 0 times" in structureProblems(extra).join("; ")
  # A declared name VBA reserves, here a local of the runner. Saw fail first: without the
  # keyword loop of `structureProblems`.
  let reserved = text.replace("Dim table As Worksheet", "Dim local As Worksheet")
  doAssert "local is a VBA keyword" in structureProblems(reserved)
  doAssert declarations(text) == bodyVars
  var fromRows: seq[string]
  for row in kitRows:
    for line in row.vba:
      fromRows.add line
  doAssert bodyLines(text) == fromRows
  let path = currentSourcePath().parentDir / "golden" / "Acceptance.bas"
  if existsEnv("NIMVBA_UPDATE_GOLDEN"):
    writeFile(path, text)
  let want = readFile(path)
  doAssert goldenDiff(text, want).len == 0, goldenDiff(text, want)
  doAssert goldenDiff(text & "x", want).startsWith("line ")

const
  refusalRows = [("c-greet", "MyLib.greet(")]
    ## The rows that type a VBA-only function into a cell on purpose, and the VBA call of it.
  libraries = {
    "Accept": "examples/acceptance/accept.nim",
    "MyLib": "examples/mylib/mylib.nim",
    "Gone": "examples/acceptance/side.nim",
  }

func cellCalls(line: string): seq[string] =
  ## The names called in a formula `line` writes as one string literal after `Formula2 = `.
  let at = line.find("Formula2 = \"=")
  if at < 0:
    return
  var i = at + "Formula2 = \"=".len
  while i < line.len and line[i] != '"':
    if line[i] in IdentStartChars:
      let start = i
      while i < line.len and line[i] in IdentChars:
        inc i
      if i < line.len and line[i] == '(':
        result.add line[start ..< i]
    else:
      inc i

proc cellMarks(dir: string): seq[tuple[name: string, cell: bool, form: string]] =
  ## Every export of the kit's libraries with its manifest's `cell` and `form`,
  ## from a compile to C of each library as the Windows DLL.
  let root = currentSourcePath().parentDir.parentDir
  for (name, source) in libraries:
    let (output, code) = execCmdEx(
      quoteShell(getCurrentCompilerExe()) &
        " c --compileOnly --app:lib --os:windows --cpu:amd64 --hints:off --warnings:off" &
        " --nimcache:" & quoteShell(dir / name & "-cache") & " -o:" &
        quoteShell(dir / name & ".dll") & " " & quoteShell(root / source)
    )
    doAssert code == 0, source & ":\n" & output
    for e in parseFile(dir / name & ".json")["exports"]:
      result.add (e["name"].getStr, e["cell"].getBool, e["form"].getStr)

block rows_and_cell_marks_agree:
  # A function a row types into a cell is marked for cells, unless the row is a refusal
  # row; every function marked for cells is typed into a cell by some row.
  let dir = getTempDir() / "nimvba-tacceptrows-" & $getCurrentProcessId()
  createDir(dir)
  let marks = cellMarks(dir)
  removeDir(dir)
  var used: seq[string]
  for row in kitRows:
    for line in row.vba:
      for name in cellCalls(line):
        var found, marked = false
        for m in marks:
          if m.name == name:
            found = true
            marked = marked or m.cell
        doAssert found, row.id & " types " & name & ", which no library exports"
        var refused = false
        for (id, _) in refusalRows:
          if row.id == id:
            refused = true
        if refused:
          doAssert not marked, row.id & ": " & name & " is marked for cells"
        else:
          doAssert marked, row.id & ": " & name & " is not marked for cells"
          if name notin used:
            used.add name
  for m in marks:
    if m.cell:
      doAssert m.name in used,
        m.name & " is marked for cells and no row types it into a cell"
  for (id, call) in refusalRows:
    # The refused row expects `#VALUE!`; the same function called by VBA expects its value.
    var refusal, fromVba = false
    for row in kitRows:
      if row.id == id:
        let cells = row.expect.cells
        refusal =
          row.expect.kind == ekValues and cells.len == 1 and cells[0].len == 1 and
          cells[0][0].kind == ckError and cells[0][0].errorCode == valueCode
      for line in row.vba:
        if call in line and row.expect.kind == ekValues and
            row.expect.cells[0][0].kind == ckString:
          fromVba = true
    doAssert refusal, id & " does not expect #VALUE!"
    doAssert fromVba, id & ": no row calls " & call & ") from VBA and expects its text"
  doAssert cellCalls("work.Range(\"T1\").Formula2 = \"=S1*2\"").len == 0
  doAssert cellCalls("work.Range(\"F1\").Formula2 = \"=a(b(1))\"") == @["a", "b"]
