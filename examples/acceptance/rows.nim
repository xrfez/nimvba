## The rows of the Excel acceptance kit: the VBA each row runs and what it must give.
##
## Each row's `vba` lines put what Excel produced into `got`. `verdict` compares `got` with the
## row's expectation and returns `ok`, `FAIL` with the first difference, or `fact`, which
## reports without judging. Every expected value is written here as a literal; only the
## 200,000 x 96 rows, too big to write out, name a closed form (`bigValue`, `BigForm`).
import std/[math, parseutils, strutils]
import nimvba

type
  RowKind* = enum ## Whether a row may end Excel.
    rkCheck ## safe: the rows before the risky block run in under 30 s together
    rkRisky ## may hang or end Excel: the workbook is saved before it runs

  ExpectKind* = enum ## How a row's result is judged.
    ekValues ## `got` equals `cells` exactly
    ekError ## `got` is VBA error `number` from `source` with exactly `text`
    ekExcelError
      ## `got` is Excel's error `number`; its text is localised and not compared
    ekPlace ## the DLL is the first build and lies in the workbook's or a OneDrive folder
    ekDigest ## a digest of 200,000 x 96 numbers with no wrong cell
    ekVersion ## `next`, from the DLL copied over the loaded one; an error is a FAIL
    ekText ## column 3 equals `cells`; where column 2 differs is a fact
    ekSpecial ## row 3, column 2 is `#NUM!`
    ekPrefix ## one text cell with the prefix and any required measurements
    ekCellSwap
      ## a cell of `build` read before and after a full recalculation: `next` after
    ekFreed ## the frees, whether the DLL is gone, then `version`, which must be `next`
    ekSeconds ## the marked seconds of `TimedCalls` calls; never a FAIL
    ekUnknownNames
      ## the count, the total and the names Excel does not know; never a FAIL
    ekXlmNames
      ## refused on write, accepted and what the cell showed, and free;
      ## never a FAIL
    ekErrAfterCall
      ## `Err.Number` after a library call that followed an error; never a FAIL

  BigForm* = enum ## What each cell of a 200,000 x 96 table must hold.
    bfPlain ## `bigValue(r, c)`
    bfDoubled ## twice that
    bfTripled ## three times that
    bfShares ## that divided by the sum of its row

  Expect* = object ## What a row expects of its result.
    kind*: ExpectKind
    cells*: seq[seq[Cell]] ## ekValues, ekVersion
    number*: int ## the VBA error number
    source*: string ## the module that raised it
    text*: string ## the error text; `{f}` stands for the workbook's folder
    fields*: seq[string] ## ekPrefix: ordered measurement labels after the prefix
    form*: BigForm ## ekDigest
    timed*: bool ## the detail reports the seconds the row marked
    limit*: float64 ## when above 0, more marked seconds than this are a FAIL

  Row* = object ## One row of the acceptance run.
    id*: string
    kind*: RowKind
    vba*: seq[string] ## the body: statements that set `got`
    expect*: Expect
    budget*: int ## risky rows: seconds before the owner may end Excel

  Verdict* = object ## The judgment of one row.
    status*: string ## `ok`, `FAIL` or `fact`
    detail*: string

const
  BigRows* = 200_000 ## Rows of the large table the timing rows use.
  BigColumns* = 96 ## Columns of the large table the timing rows use.
  TimedCalls = 100_000 ## Calls the timing rows of one function make.
  CellChars = 32_767 ## Characters one Excel cell holds.
  valueErrorCode = 0x800A07DF'i32 # #VALUE!
  numErrorCode = 0x800A07F4'i32 # #NUM!

func bigValue*(r, c: int): float64 =
  ## The number at row `r` and column `c` (both from 1) of the 200,000 x 96 table.
  float64(r * 100 + c)

func n(x: float64): Cell =
  numberCell(x)
func t(s: string): Cell =
  stringCell(s)
func e(): Cell =
  emptyCell()
func numError(): Cell =
  errorCell(numErrorCode)

func values(cells: varargs[seq[Cell]]): Expect =
  Expect(kind: ekValues, cells: @cells)

func vbaError(number: int, source, text: string): Expect =
  Expect(kind: ekError, number: number, source: source, text: text)

func excelError(number: int): Expect =
  Expect(kind: ekExcelError, number: number)

func timedCalls(id, function: string): Row =
  ## A row that times `TimedCalls` VBA calls of `function`, which takes two Long arguments.
  Row(
    id: id,
    vba: @[
      "mark = Timer",
      "For k = 1 To " & $TimedCalls,
      "v = " & function & "(k, 1)",
      "Next",
      "mark = Timer - mark",
      "got = v",
    ],
    expect: Expect(kind: ekSeconds),
  )

func digestOf(form: BigForm, limit = 0.0): Expect =
  Expect(kind: ekDigest, form: form, timed: true, limit: limit)

func xlmNamesLines(): seq[string] =
  # The `j-xlm` body. Every name is written into the scratch cell.
  result = @[
    "v = Accept.xlmNames()",
    "xlmRefused = 0",
    "xlmAccepted = 0",
    "xlmFree = 0",
    "xlmNames = \"\"",
    "xlmShown = \"\"",
    "xlmStep = \"absent\"",
    # The cell is cleared and `res` set before each write, and `Err.Number` is read straight
    # after the write and cleared, so a refused name cannot show the one before it.
    # `nimvbaprobe` is no Excel function, so it must come out free; `step` must come out
    # refused on the write, or the method proves nothing.
    "On Error Resume Next",
    "For k = LBound(v) To UBound(v)",
  ]
  result.add "work.Range(\"Z1\").ClearContents"
  result.add "res = \"\""
  result.add "work.Range(\"Z1\").Formula2 = \"=\" & v(k) & \"()\""
  result.add "xlmCode = Err.Number"
  result.add "Err.Clear"
  result.add "If xlmCode <> 0 Then"
  result.add "res = \"refused\""
  result.add "xlmRefused = xlmRefused + 1"
  result.add "xlmNames = xlmNames & \" \" & v(k) & \"(\" & xlmCode & \")\""
  result.add "End If"
  result.add "If xlmCode = 0 Then"
  result.add "res = CStr(work.Range(\"Z1\").Value2)"
  result.add "Err.Clear"
  result.add "If res = \"Error 2029\" Then"
  result.add "xlmFree = xlmFree + 1"
  result.add "End If"
  result.add "If res <> \"Error 2029\" Then"
  result.add "xlmAccepted = xlmAccepted + 1"
  result.add "xlmShown = xlmShown & \" \" & v(k) & \"(\" & Left(res, 20) & \")\""
  result.add "End If"
  result.add "End If"
  result.add "If v(k) = \"step\" Then"
  result.add "xlmStep = Left(res, 20)"
  result.add "End If"
  result.add "Next"
  result.add "work.Range(\"Z1\").ClearContents"
  result.add "res = \"\""
  result.add "work.Range(\"Z1\").Formula2 = \"=\" & \"nimvbaprobe\" & \"()\""
  result.add "xlmCode = Err.Number"
  result.add "Err.Clear"
  result.add "If xlmCode <> 0 Then"
  result.add "res = \"refused\""
  result.add "End If"
  result.add "If xlmCode = 0 Then"
  result.add "res = CStr(work.Range(\"Z1\").Value2)"
  result.add "End If"
  result.add "On Error GoTo Failed"
  result.add "work.Range(\"Z1\").ClearContents"
  result.add "got = Array(xlmRefused, xlmFree, xlmNames, xlmStep, res, xlmShown, " &
    "UBound(v) - LBound(v) + 1, xlmAccepted)"

const
  sampleTimes2 = values(
    @[n(22), n(24), n(26), n(28)],
    @[n(42), n(44), n(46), n(48)],
    @[n(62), n(64), n(66), n(68)],
    @[n(82), n(84), n(86), n(88)],
    @[n(102), n(104), n(106), n(108)],
    @[n(122), n(124), n(126), n(128)],
    @[n(142), n(144), n(146), n(148)],
    @[n(162), n(164), n(166), n(168)],
    @[n(182), n(184), n(186), n(188)],
    @[n(202), n(204), n(206), n(208)],
  )
  sampleTimes3 = values(
    @[n(33), n(36), n(39), n(42)],
    @[n(63), n(66), n(69), n(72)],
    @[n(93), n(96), n(99), n(102)],
    @[n(123), n(126), n(129), n(132)],
    @[n(153), n(156), n(159), n(162)],
    @[n(183), n(186), n(189), n(192)],
    @[n(213), n(216), n(219), n(222)],
    @[n(243), n(246), n(249), n(252)],
    @[n(273), n(276), n(279), n(282)],
    @[n(303), n(306), n(309), n(312)],
  )
  sampleShares = values(
    @[n(11 / 50), n(12 / 50), n(13 / 50), n(14 / 50)],
    @[n(21 / 90), n(22 / 90), n(23 / 90), n(24 / 90)],
    @[n(31 / 130), n(32 / 130), n(33 / 130), n(34 / 130)],
    @[n(41 / 170), n(42 / 170), n(43 / 170), n(44 / 170)],
    @[n(51 / 210), n(52 / 210), n(53 / 210), n(54 / 210)],
    @[n(61 / 250), n(62 / 250), n(63 / 250), n(64 / 250)],
    @[n(71 / 290), n(72 / 290), n(73 / 290), n(74 / 290)],
    @[n(81 / 330), n(82 / 330), n(83 / 330), n(84 / 330)],
    @[n(91 / 370), n(92 / 370), n(93 / 370), n(94 / 370)],
    @[n(101 / 410), n(102 / 410), n(103 / 410), n(104 / 410)],
  )
  summary = values(@[t"numbers", n(40)], @[t"rows", n(10)])
  putRow = values(@[n(1), n(2), n(3)], @[e(), e(), e()])
  typedArrayText =
    "normalizeRows: values: a typed array cannot hold this value; " &
    "declare the variable As Variant"
  # Literals measured from Accept.dll under Wine, not computed here.
  textU = @[
    @[n(5.0)],
    @[n(20.0)],
    @[n(2.4691357802469134e19)],
    @[n(-3.0)],
    @[n(1.0)],
    @[n(14.0)],
    @[n(200.0)],
    @[n(18014398509481984.0)],
    @[errorCell(valueErrorCode)],
    @[errorCell(valueErrorCode)],
    @[errorCell(valueErrorCode)],
    @[errorCell(valueErrorCode)],
    @[errorCell(valueErrorCode)],
    @[errorCell(valueErrorCode)],
  ]

  unknownNamesRow = @[
    "v = Accept.excelNames()",
    "unknownCount = 0",
    "unknownNames = \"\"",
    # Excel refuses most of these formulas for want of arguments, which is an error here
    # and means it knows the name. The cell is cleared first and `res` is set before the
    # read, so a refused name cannot show the one before it, and the `If` cannot raise.
    "On Error Resume Next",
    "For k = LBound(v) To UBound(v)",
    "work.Range(\"Z1\").ClearContents",
    "res = \"\"",
    "work.Range(\"Z1\").Formula2 = \"=\" & v(k) & \"()\"",
    "res = CStr(work.Range(\"Z1\").Value2)",
    "If res = \"Error 2029\" Then",
    "unknownCount = unknownCount + 1",
    "unknownNames = unknownNames & \" \" & v(k)",
    "End If",
    "Next",
    "On Error GoTo Failed",
    "work.Range(\"Z1\").ClearContents",
    "got = Array(unknownCount, UBound(v) - LBound(v) + 1, unknownNames)",
  ]
    ## Writes `=name()` for every name of the library's list into a scratch cell; Excel
    ## shows `#NAME?` for one it does not know.

  xlmNamesRow = xlmNamesLines()
    ## Writes `=name()` into the scratch cell Z1 for every name of `xlmnames.txt`. A write
    ## that raises is refused on write (with `Err.Number`); a cell that shows anything but
    ## `#NAME?` is accepted, with what it showed; `#NAME?` is free. The detail reports those
    ## three groups, cut at the cell limit. `step` must be refused on the write. No other
    ## cell is written.

  freedRow = @[
    "dllName = \"Accept.dll\"", "frees = 0", "For k = 1 To 1000",
    "handle = GetModuleHandleW(StrPtr(dllName))", "If handle <> 0 Then",
    "If FreeLibrary(handle) <> 0 Then", "frees = frees + 1", "End If", "End If", "Next",
    "handle = GetModuleHandleW(StrPtr(dllName))", "v = Accept.version()",
    "got = Array(frees, handle = 0, v)",
  ] ## Frees Accept.dll until Windows no longer has it loaded, then calls `version`.

  kitTexts* = [
    " 2.5 ", "1e0001", "12345678901234567890", "-1.5", ".5", "007", "1E+2",
    "9007199254740993", "1,000", "$5", "50%", "1/2/2020", "1_000", "1e400",
  ] ## The fourteen texts the f-text row writes, one per cell of S1:S14.

  kitRows*: seq[Row] = @[
    Row(
      id: "a-place",
      vba: @[
        "got = Array(Application.Version, Application.OperatingSystem, " &
          "ThisWorkbook.Path, Accept.where(), Accept.kit(), Accept.version())"
      ],
      expect: Expect(kind: ekPlace),
    ),
    Row(id: "b-add", vba: @["got = MyLib.addInts(3, 4)"], expect: values(@[n(7)])),
    Row(
      id: "b-overflow",
      vba: @["got = MyLib.addInts(2147483647, 1)"],
      expect: vbaError(20003, "MyLib", "addInts: over- or underflow"),
    ),
    Row(
      id: "b-scale",
      vba: @[
        "work.Range(\"A1:D10\").Value2 = Accept.sample()",
        "got = MyLib.scaleBy(work.Range(\"A1:D10\").Value2, 3)",
      ],
      expect: sampleTimes3,
    ),
    Row(
      id: "b-summarize",
      vba: @["got = MyLib.summarize(work.Range(\"A1:D10\").Value2)"],
      expect: summary,
    ),
    Row(
      id: "b-greet",
      vba: @[
        "got = MyLib.greet(\"J\" & ChrW(246) & \"rg \" & ChrW(&HD83D) & " &
          "ChrW(&HDE00))"
      ],
      expect: values(@[t"hello, Jörg 😀"]),
    ),
    Row(
      id: "b-greet-empty",
      vba: @["got = MyLib.greet(\"\")"],
      expect: vbaError(20003, "MyLib", "greet: name is empty"),
    ),
    Row(
      id: "b-twice",
      vba: @["got = MyLib.twice(work.Range(\"A1:D10\").Value2)"],
      expect: sampleTimes2,
    ),
    Row(
      id: "b-normalize",
      vba: @["v = work.Range(\"A1:D10\").Value2", "MyLib.normalizeRows v", "got = v"],
      expect: sampleShares,
    ),
    Row(
      id: "b-areas",
      vba:
        @["got = MyLib.summarize(Union(work.Range(\"A1\"), " & "work.Range(\"C3\")))"],
      expect:
        vbaError(20003, "MyLib", "summarize: cells: a Range with more than one area"),
    ),
    # alias, error, lib, ptrsafe and step each name a function and another's parameter.
    Row(
      id: "b-words",
      vba: @[
        "got = Array(Accept.alias(1), Accept.error(1), Accept.lib(1), " &
          "Accept.ptrsafe(1), Accept.step(1))"
      ],
      expect: values(@[n(2), n(3), n(4), n(5), n(6)]),
    ),
    Row(
      id: "c-add",
      vba: @[
        "work.Range(\"F1\").Formula2 = \"=addInts(A1,B1)\"",
        "got = work.Range(\"F1\").Value2",
      ],
      expect: values(@[n(23)]),
    ),
    Row(
      id: "c-scale",
      vba: @[
        "work.Range(\"F3\").Formula2 = \"=scaleBy(A1:D10,3)\"",
        "got = work.Range(\"F3\").Resize(10, 4).Value2",
      ],
      expect: sampleTimes3,
    ),
    Row(
      id: "c-summarize",
      vba: @[
        "work.Range(\"K1\").Formula2 = \"=summarize(A1:D10)\"",
        "got = work.Range(\"K1\").Resize(2, 2).Value2",
      ],
      expect: summary,
    ),
    Row(
      id: "c-greet",
      vba: @[
        "work.Range(\"A12\").Value2 = \"J\" & ChrW(246) & \"rg\"",
        "work.Range(\"F14\").Formula2 = \"=greet(A12)\"",
        "got = work.Range(\"F14\").Value2",
      ],
      expect: values(@[errorCell(valueErrorCode)]),
    ),
    Row(
      id: "c-twice",
      vba: @[
        "work.Range(\"K5\").Formula2 = \"=twice(A1:D10)\"",
        "got = work.Range(\"K5\").Resize(10, 4).Value2",
      ],
      expect: sampleTimes2,
    ),
    # The cell z-swap-cell recalculates after the swap; written here, before any risky row.
    Row(
      id: "c-build",
      vba: @[
        "work.Range(\"AA1\").Formula2 = \"=build()\"",
        "got = work.Range(\"AA1\").Value2",
      ],
      expect: values(@[t"first"]),
    ),
    # A list written back by a table parameter is a 1 x 2 Double() (tests/windows/tforms.nim).
    Row(
      id: "d-list",
      vba: @[
        "v = Array(1#, 3#)", "MyLib.normalizeRows v",
        "got = Array(TypeName(v), v(1, 1), v(1, 2))",
      ],
      expect: values(@[t"Double()", n(0.25), n(0.75)]),
    ),
    Row(
      id: "d-cell",
      vba: @["v = 4#", "MyLib.normalizeRows v", "got = v"],
      expect: values(@[n(1)]),
    ),
    Row(
      id: "d-double",
      vba: @[
        "ReDim dd(1 To 2, 1 To 2)", "dd(1, 1) = 1", "dd(1, 2) = 3", "dd(2, 1) = 2",
        "dd(2, 2) = 2", "MyLib.normalizeRows dd",
        "got = Array(TypeName(dd), dd(1, 1), dd(1, 2), dd(2, 1), dd(2, 2))",
      ],
      expect: values(@[t"Double()", n(0.25), n(0.75), n(0.5), n(0.5)]),
    ),
    Row(
      id: "d-long",
      vba: @[
        "ReDim ll(1 To 1, 1 To 2)", "ll(1, 1) = 1", "ll(1, 2) = 3",
        "MyLib.normalizeRows ll",
      ],
      expect: vbaError(20003, "MyLib", typedArrayText),
    ),
    Row(
      id: "d-long-kept",
      vba: @["got = Array(TypeName(ll), ll(1, 1), ll(1, 2))"],
      expect: values(@[t"Long()", n(1), n(3)]),
    ),
    # The same Variant as both write-back parameters: the second replacement is the one
    # left (tests/windows/taccept.nim pins it).
    Row(
      id: "d-same",
      vba: @["v = work.Range(\"A1:B2\").Value2", "Accept.pair v, v", "got = v"],
      expect: values(@[n(110), n(120)], @[n(210), n(220)]),
    ),
    # One typed Double() as both write-back parameters: the second replacement is the one
    # left (tests/windows/taccept.nim pins it).
    Row(
      id: "d-same-typed",
      vba: @[
        "ReDim dd(1 To 2, 1 To 2)", "dd(1, 1) = 1", "dd(1, 2) = 2", "dd(2, 1) = 3",
        "dd(2, 2) = 4", "Accept.pair dd, dd",
        "got = Array(TypeName(dd), dd(1, 1), dd(1, 2), dd(2, 1), dd(2, 2))",
      ],
      expect: values(@[t"Double()", n(10), n(20), n(30), n(40)]),
    ),
    Row(
      id: "e-list",
      vba: @[
        "MyLib_Put work.Range(\"P1\"), Array(1, 2, 3)",
        "got = work.Range(\"P1:R2\").Value2",
      ],
      expect: putRow,
    ),
    Row(
      id: "e-one-row",
      vba: @[
        "MyLib_Put work.Range(\"P4\"), Accept.oneRow()",
        "got = work.Range(\"P4:R5\").Value2",
      ],
      expect: putRow,
    ),
    Row(
      id: "e-empty-list",
      vba: @["MyLib_Put work.Range(\"P8\"), Array()"],
      expect: excelError(1004),
    ),
    Row(
      id: "e-zero-rows",
      vba: @["MyLib_Put work.Range(\"P8\"), Accept.zeroRows()"],
      expect: excelError(1004),
    ),
    Row(
      id: "e-untouched",
      vba: @["got = work.Range(\"P8:R10\").Value2"],
      expect: values(@[e(), e(), e()], @[e(), e(), e()], @[e(), e(), e()]),
    ),
    Row(
      id: "f-text",
      vba: @[
        "work.Range(\"S1:S14\").NumberFormat = \"@\"",
        "work.Range(\"S1:S14\").Value2 = Accept.texts()",
        "work.Range(\"T1:T14\").Formula2 = \"=S1*2\"",
        "work.Range(\"U1\").Formula2 = \"=acceptTwice(S1:S14)\"",
        "got = work.Range(\"S1:U14\").Value2",
      ],
      expect: Expect(kind: ekText, cells: textU),
    ),
    Row(
      id: "g-special",
      vba: @[
        "work.Range(\"W3\").Value2 = 1E+308",
        "work.Range(\"X3\").Formula2 = \"=acceptTwice(W3)\"",
        "got = work.Range(\"W1:Y3\").Value2",
      ],
      expect: Expect(kind: ekSpecial),
    ),
    # Whether a library call clears an error VBA's `On Error Resume Next` let pass before it.
    Row(
      id: "g-err",
      vba: @[
        "k = 0", "On Error Resume Next", "v = 1 / k", "v = Accept.addLongs(1, 2)",
        "got = Err.Number", "Err.Clear", "On Error GoTo Failed",
      ],
      expect: Expect(kind: ekErrAfterCall),
    ),
    Row(
      id: "h-selfcheck",
      vba: @["got = MyLib_SelfCheck()"],
      expect: Expect(kind: ekPrefix, text: "ok"),
    ),
    Row(
      id: "i-missing",
      vba: @["got = Gone.ping()"],
      expect: vbaError(
        20001, "Gone",
        "Gone.dll was not found beside this workbook ({f}\\Gone.dll). Copy it into that folder.",
      ),
    ),
    Row(
      id: "i-missing-again",
      vba: @["got = Gone.ping()"],
      expect: vbaError(
        20001, "Gone",
        "Gone.dll was not found beside this workbook ({f}\\Gone.dll). Copy it into that folder.",
      ),
    ),
    Row(
      id: "i-32bit",
      vba: @["got = Bits.ping()"],
      expect: vbaError(
        20001, "Bits",
        "{f}\\Bits.dll is not a 64-bit Windows library (Windows error 193).",
      ),
    ),
    Row(
      id: "i-stale",
      vba: @["got = Stale.ping(1)"],
      expect: vbaError(
        20002,
        "Stale",
        "Stale.bas does not match Stale.dll (ping changed or is missing). " &
          "Import the Stale.bas built with this DLL.",
      ),
    ),
    Row(id: "i-still", vba: @["got = MyLib.addInts(1, 2)"], expect: values(@[n(3)])),
    # After every judged safe row, so they cannot disturb one, and before the first risky
    # row, whose save writes their results to disk.
    timedCalls("j-time-vba", "Accept.addLongs"),
    timedCalls("j-time-formula", "MyLib.addInts"),
    # Risky, though its verdict is a fact: one formula that made Excel wait would lose
    # every result before it. 120 s is over a quarter of a second for each of the 453 names.
    Row(
      id: "j-names",
      kind: rkRisky,
      budget: 120,
      vba: unknownNamesRow,
      expect: Expect(kind: ekUnknownNames),
    ),
    Row(
      id: "z-special",
      kind: rkRisky,
      budget: 30,
      vba: @[
        "MyLib_Put work.Range(\"W1\"), Accept.specials()",
        "work.Range(\"W2\").Formula2 = \"=specials()\"",
        "got = work.Range(\"W1:Y2\").Value2",
      ],
      expect: values(
        @[numError(), numError(), numError()], @[numError(), numError(), numError()]
      ),
    ),
    Row(
      id: "z-make",
      kind: rkRisky,
      budget: 120,
      vba: @[
        "Set bigBook = Workbooks.Add", "Set bigSheet = bigBook.Worksheets(1)",
        "bigData = Accept.big(200000, 96)",
        "got = Array(UBound(bigData, 1), UBound(bigData, 2))",
      ],
      expect: values(@[n(200_000), n(96)]),
    ),
    Row(
      id: "z-put",
      kind: rkRisky,
      budget: 300,
      vba: @[
        "mark = Timer",
        "MyLib_Put bigSheet.Range(\"A1\"), bigData",
        "mark = Timer - mark",
        "bigData = Empty",
        "got = Array(bigSheet.Range(\"A1\").Value2, bigSheet.Range(\"CR200000\").Value2, " &
          "bigSheet.Range(\"A200001\").Value2)",
      ],
      expect:
        Expect(kind: ekValues, cells: @[@[n(101), n(20_000_096), e()]], timed: true),
    ),
    Row(
      id: "z-read",
      kind: rkRisky,
      budget: 300,
      vba: @[
        "mark = Timer", "v = bigSheet.Range(\"A1:CR200000\").Value2",
        "mark = Timer - mark", "got = Accept.digest(\"z-read\", v)",
      ],
      expect: digestOf(bfPlain),
    ),
    Row(
      id: "z-return",
      kind: rkRisky,
      budget: 120,
      vba: @[
        "mark = Timer", "res = MyLib.scaleBy(v, 3)", "mark = Timer - mark",
        "got = Accept.digest(\"z-return\", res)",
      ],
      expect: digestOf(bfTripled, 10),
    ),
    Row(
      id: "z-twice",
      kind: rkRisky,
      budget: 120,
      vba: @[
        "mark = Timer", "res = MyLib.twice(v)", "mark = Timer - mark",
        "got = Accept.digest(\"z-twice\", res)",
      ],
      expect: digestOf(bfDoubled, 10),
    ),
    Row(
      id: "z-writeback",
      kind: rkRisky,
      budget: 120,
      vba: @[
        "mark = Timer", "MyLib.normalizeRows v", "mark = Timer - mark",
        "got = Accept.digest(\"z-writeback\", v)",
      ],
      expect: digestOf(bfShares, 10),
    ),
    Row(
      id: "z-close",
      kind: rkRisky,
      budget: 120,
      vba: @[
        "bigBook.Close False", "Set bigSheet = Nothing", "Set bigBook = Nothing",
        "v = Empty", "res = Empty", "got = \"closed\"",
      ],
      expect: values(@[t"closed"]),
    ),
    Row(
      id: "z-cost",
      kind: rkRisky,
      budget: 120,
      vba: @["got = Accept.cost(20000, 96)"],
      expect: Expect(
        kind: ekPrefix,
        text: "ns per cell: wall clock, ",
        fields: @[
          "allocate", "free", "write text", "read text", "map numbers stored as text",
          "map plain numbers", "map words",
        ],
      ),
    ),
    Row(
      id: "z-loop",
      kind: rkRisky,
      budget: 300,
      vba: @["got = MeasureScale()"],
      expect: Expect(
        kind: ekPrefix,
        text: "seconds: ",
        fields: @[
          "read 20000 x 96", "passes", "times 3 VBA 20000 x 96", "passes",
          "times 3 DLL 20000 x 96", "passes", "write 20000 x 96", "passes",
          "median VBA 20000 x 96", "passes", "median DLL 20000 x 96", "passes",
          "write 20000 x 1", "passes", "cell by cell 2000 x 96", "passes",
        ],
      ),
    ),
    Row(
      id: "z-swap-first",
      kind: rkRisky,
      budget: 30,
      vba: @[
        "Accept_Unload",
        "FileCopy ThisWorkbook.Path & \"\\AcceptNext.dll\", ThisWorkbook.Path & \"\\Accept.dll\"",
        "got = Accept.version()",
      ],
      expect: Expect(kind: ekVersion, cells: @[@[t"next"]]),
    ),
    Row(
      id: "z-swap-cell",
      kind: rkRisky,
      budget: 30,
      vba: @[
        "v = work.Range(\"AA1\").Value2", "Application.CalculateFull",
        "got = Array(v, work.Range(\"AA1\").Value2)",
      ],
      expect: Expect(kind: ekCellSwap),
    ),
    # Frees Accept.dll as another workbook's unload would, without Accept_Unload: the
    # module still takes it as bound, and its next call meets error 453 and binds again.
    Row(
      id: "z-freed",
      kind: rkRisky,
      budget: 30,
      vba: freedRow,
      expect: Expect(kind: ekFreed),
    ),
    Row(
      id: "z-swap",
      kind: rkRisky,
      budget: 30,
      vba: @["got = Accept.version()"],
      expect: Expect(kind: ekVersion, cells: @[@[t"next"]]),
    ),
    # Last, after z-swap: one formula that blocks Excel would lose only this row; every
    # other result is already in the table and saved.
    Row(
      id: "j-xlm",
      kind: rkRisky,
      budget: 120,
      vba: xlmNamesRow,
      expect: Expect(kind: ekXlmNames),
    ),
  ] ## Every row of the acceptance run, in the order it runs.

# ---------------------------------------------------------------------------
# Showing and comparing cells
# ---------------------------------------------------------------------------

func errorName(code: int32): string =
  case code
  of 0x800A07D0'i32:
    "#NULL!"
  of 0x800A07D7'i32:
    "#DIV/0!"
  of 0x800A07DF'i32:
    "#VALUE!"
  of 0x800A07E7'i32:
    "#REF!"
  of 0x800A07ED'i32:
    "#NAME?"
  of 0x800A07F4'i32:
    "#NUM!"
  of 0x800A07FA'i32:
    "#N/A"
  else:
    "error " & $code

func show(x: float64): string =
  # Whole numbers as Excel shows them; others with every digit a double needs.
  if x == x and abs(x) < 1e15 and x == float64(int64(x)):
    $int64(x)
  else:
    $x

func show(c: Cell): string =
  case c.kind
  of ckEmpty:
    "Empty"
  of ckNumber:
    show(c.number)
  of ckBoolean:
    (if c.boolean: "True" else: "False")
  of ckString:
    "\"" & c.text & "\""
  of ckError:
    errorName(c.errorCode)

func show(cells: seq[seq[Cell]]): string =
  if cells.len == 1 and cells[0].len == 1:
    show(cells[0][0])
  elif cells.len == 0:
    "nothing"
  else:
    "a table of " & $cells.len & " x " & $cells[0].len

func same(a, b: Cell): bool =
  if a.kind != b.kind:
    return false
  case a.kind
  of ckEmpty:
    true
  of ckNumber:
    a.number == b.number or (a.number != a.number and b.number != b.number)
  of ckBoolean:
    a.boolean == b.boolean
  of ckString:
    a.text == b.text
  of ckError:
    a.errorCode == b.errorCode

func errorText(got: seq[seq[Cell]]): string =
  ## The text of a VBA error the row caught, or "".
  if got.len == 1 and got[0].len == 1 and got[0][0].kind == ckString and
      got[0][0].text.startsWith("ERROR "):
    result = got[0][0].text

func difference(got, want: seq[seq[Cell]]): string =
  ## The first difference, or "" when `got` equals `want`.
  let caught = errorText(got)
  if caught.len > 0:
    return caught
  let width =
    if want.len > 0:
      want[0].len
    else:
      0
  var shapeOk = got.len == want.len
  for line in got:
    if line.len != width:
      shapeOk = false
  if not shapeOk:
    let gotWidth =
      if got.len > 0:
        got[0].len
      else:
        0
    return
      "shape: got " & $got.len & " x " & $gotWidth & ", want " & $want.len & " x " &
      $width
  for r in 0 ..< want.len:
    for c in 0 ..< width:
      if not same(got[r][c], want[r][c]):
        return
          "row " & $(r + 1) & ", column " & $(c + 1) & ": got " & show(got[r][c]) &
          ", want " & show(want[r][c])

# ---------------------------------------------------------------------------
# The 200,000 x 96 tables
# ---------------------------------------------------------------------------

func bigWant(form: BigForm, r, c: int): float64 =
  case form
  of bfPlain:
    bigValue(r, c)
  of bfDoubled:
    2 * bigValue(r, c)
  of bfTripled:
    3 * bigValue(r, c)
  # The row r sums to 9600 r + 4656, a whole number a double holds exactly.
  of bfShares:
    bigValue(r, c) / float64(9600 * r + 4656)

func rowOf(id: string): int =
  ## The index of the row named `id`, or -1.
  result = -1
  for i, row in kitRows:
    if row.id == id:
      return i

proc digestOf*(id: string, values: seq[seq[float64]]): seq[string] {.raises: [].} =
  ## Compares a 200,000 x 96 table with what row `id` expects, without building cells.
  ## Returns `digest`, `id`, the count of wrong cells and the first difference; the count is
  ## `-1` when the shape is wrong or `id` is not a digest row.
  let i = rowOf(id)
  if i < 0 or kitRows[i].expect.kind != ekDigest:
    return @["digest", id, "-1", "no digest row named " & id]
  let form = kitRows[i].expect.form
  var shapeOk = values.len == BigRows
  for line in values:
    if line.len != BigColumns:
      shapeOk = false
  if not shapeOk:
    let width =
      if values.len > 0:
        values[0].len
      else:
        0
    return @[
      "digest",
      id,
      "-1",
      "shape: got " & $values.len & " x " & $width & ", want " & $BigRows & " x " &
        $BigColumns,
    ]
  var wrong = 0
  var first = ""
  for r in 0 ..< BigRows:
    for c in 0 ..< BigColumns:
      let want = bigWant(form, r + 1, c + 1)
      if values[r][c] != want:
        if wrong == 0:
          first =
            "row " & $(r + 1) & ", column " & $(c + 1) & ": got " & show(values[r][c]) &
            ", want " & show(want)
        inc wrong
  @["digest", id, $wrong, first]

# ---------------------------------------------------------------------------
# The verdict
# ---------------------------------------------------------------------------

func seconds(s: float64): float64 =
  # VBA's Timer restarts at midnight.
  if s < 0:
    s + 86_400
  else:
    s

func shown(s: float64): string =
  formatFloat(s, ffDecimal, 2) & " s"

func underFolder(path, folder: string): bool =
  let f = folder.strip(leading = false, chars = {'\\'})
  f.len > 0 and path.len > f.len + 1 and cmpIgnoreCase(path[0 ..< f.len], f) == 0 and
    path[f.len] == '\\'

func placeVerdict(
    got: seq[seq[Cell]], folder: string, oneDrive: openArray[string]
): Verdict =
  # got: Excel's version, the operating system, the workbook's path, `where`, `kit` and
  # `version`.
  if errorText(got).len > 0:
    return Verdict(status: "FAIL", detail: errorText(got))
  if got.len != 1 or got[0].len != 6:
    return Verdict(status: "FAIL", detail: "shape: got " & show(got) & ", want 1 x 6")
  for c in got[0]:
    if c.kind != ckString:
      return Verdict(status: "FAIL", detail: "got " & show(c) & ", want text")
  if got[0][5].text == "next":
    return
      Verdict(status: "FAIL", detail: "this folder was used before: take a fresh copy")
  if got[0][5].text != "first":
    return Verdict(
      status: "FAIL", detail: "got version " & show(got[0][5]) & ", want \"first\""
    )
  let where = got[0][3].text
  let about =
    "Excel " & got[0][0].text & " on " & got[0][1].text & "; kit " & got[0][4].text
  let web =
    folder.toLowerAscii.startsWith("http://") or
    folder.toLowerAscii.startsWith("https://")
  if not web:
    if cmpIgnoreCase(where, folder & "\\Accept.dll") == 0:
      return Verdict(status: "ok", detail: "local; " & about)
    return Verdict(
      status: "FAIL",
      detail:
        "Accept.dll was loaded from " & where & ", want " & folder & "\\Accept.dll; " &
        about,
    )
  for f in oneDrive:
    if underFolder(where, f) and where.endsWith("\\Accept.dll"):
      return Verdict(status: "ok", detail: "OneDrive: found " & where & "; " & about)
  Verdict(
    status: "FAIL", detail: "OneDrive: " & where & " is in no OneDrive folder; " & about
  )

func digestVerdict(id: string, got: seq[seq[Cell]]): Verdict =
  let caught = errorText(got)
  if caught.len > 0:
    return Verdict(status: "FAIL", detail: caught)
  if got.len != 1 or got[0].len != 4:
    return Verdict(status: "FAIL", detail: "got " & show(got) & ", want a digest")
  for c in got[0]:
    if c.kind != ckString:
      return Verdict(status: "FAIL", detail: "got " & show(c) & " in a digest")
  let d = got[0]
  if d[0].text != "digest" or d[1].text != id:
    return
      Verdict(status: "FAIL", detail: "got a digest for " & d[1].text & ", want " & id)
  if d[2].text != "0":
    return
      Verdict(status: "FAIL", detail: d[2].text & " wrong cells; first: " & d[3].text)
  Verdict(status: "ok", detail: "0 wrong cells")

func textVerdict(got, want: seq[seq[Cell]]): Verdict =
  # Column 3 must match the literals. Column 2 is Excel's own doubling: a difference is a
  # fact, not a failure.
  let caught = errorText(got)
  if caught.len > 0:
    return Verdict(status: "FAIL", detail: caught)
  var width =
    if got.len > 0:
      got[0].len
    else:
      0
  var shapeOk = got.len == want.len and width == 3
  for line in got:
    if line.len != 3:
      shapeOk = false
  if not shapeOk:
    return Verdict(
      status: "FAIL",
      detail: "shape: got " & $got.len & " x " & $width & ", want " & $want.len & " x 3",
    )
  for i in 0 ..< want.len:
    if not same(got[i][2], want[i][0]):
      return Verdict(
        status: "FAIL",
        detail:
          "row " & $(i + 1) & ", column 3: got " & show(got[i][2]) & ", want " &
          show(want[i][0]),
      )
  var facts: seq[string]
  for i in 0 ..< want.len:
    if not same(got[i][1], want[i][0]):
      facts.add "row " & $(i + 1) & ": Excel " & show(got[i][1]) & ", library " &
        show(want[i][0])
  if facts.len == 0:
    Verdict(status: "ok")
  else:
    Verdict(status: "ok", detail: "Excel T differs: " & facts.join("; "))

func specialVerdict(got: seq[seq[Cell]]): Verdict =
  # X3 must be #NUM!. Row 1 is not read here: z-special writes and judges it.
  let caught = errorText(got)
  if caught.len > 0:
    return Verdict(status: "FAIL", detail: caught)
  var width =
    if got.len > 0:
      got[0].len
    else:
      0
  var shapeOk = got.len == 3 and width == 3
  for line in got:
    if line.len != 3:
      shapeOk = false
  if not shapeOk:
    return Verdict(
      status: "FAIL", detail: "shape: got " & $got.len & " x " & $width & ", want 3 x 3"
    )
  if not same(got[2][1], errorCell(numErrorCode)):
    return Verdict(
      status: "FAIL", detail: "row 3, column 2: got " & show(got[2][1]) & ", want #NUM!"
    )
  Verdict(status: "ok")

func cellText(c: Cell): string =
  if c.kind == ckString:
    c.text
  else:
    show(c)

func cellSwapVerdict(got: seq[seq[Cell]]): Verdict =
  # got: the `build` cell before and after `Application.CalculateFull`. Only the second is
  # judged; what the cell showed between the swap and the recalculation is reported.
  let caught = errorText(got)
  if caught.len > 0:
    return Verdict(status: "FAIL", detail: caught)
  if got.len != 1 or got[0].len != 2:
    return Verdict(status: "FAIL", detail: "shape: got " & show(got) & ", want 1 x 2")
  let before = "before the recalculation the cell showed " & show(got[0][0])
  if same(got[0][1], stringCell("next")):
    Verdict(status: "ok", detail: before)
  elif same(got[0][1], stringCell("first")):
    Verdict(
      status: "FAIL", detail: "the cell still shows the old DLL's \"first\"; " & before
    )
  else:
    Verdict(
      status: "FAIL",
      detail:
        "after the recalculation: got " & show(got[0][1]) & ", want \"next\"; " & before,
    )

func freedVerdict(got: seq[seq[Cell]]): Verdict =
  # got: the successful frees, whether Windows no longer had the DLL loaded, and `version`.
  let caught = errorText(got)
  if caught.len > 0:
    return Verdict(status: "FAIL", detail: caught)
  if got.len != 1 or got[0].len != 3 or got[0][0].kind != ckNumber or
      got[0][1].kind != ckBoolean:
    return Verdict(
      status: "FAIL",
      detail:
        "got " & show(got) & ", want the frees, whether the DLL is gone and the version",
    )
  let frees = show(got[0][0])
  if got[0][0].number < 1:
    Verdict(status: "FAIL", detail: "Accept.dll was not loaded: nothing was freed")
  elif not got[0][1].boolean:
    Verdict(
      status: "FAIL", detail: "Accept.dll is still loaded after " & frees & " frees"
    )
  elif not same(got[0][2], stringCell("next")):
    Verdict(
      status: "FAIL",
      detail:
        "version after " & frees & " frees: got " & show(got[0][2]) & ", want \"next\"",
    )
  else:
    Verdict(
      status: "ok", detail: "gone after " & frees & " calls of FreeLibrary; bound again"
    )

func secondsVerdict(got: seq[seq[Cell]], markSeconds: float64): Verdict =
  let caught = errorText(got)
  Verdict(
    status: "fact",
    detail:
      if caught.len > 0:
        caught
      else:
        formatFloat(seconds(markSeconds), ffDecimal, 3) & " s for " & $TimedCalls &
          " calls",
  )

func namesVerdict(got: seq[seq[Cell]]): Verdict =
  # got: the count of unknown names, the count of all names and the unknown ones, each
  # behind a space.
  var detail = errorText(got)
  if detail.len == 0:
    if got.len == 1 and got[0].len == 3 and got[0][0].kind == ckNumber and
        got[0][1].kind == ckNumber:
      detail = show(got[0][0]) & " of " & show(got[0][1]) & " names unknown to Excel"
      if got[0][0].number > 0:
        detail.add ": " & cellText(got[0][2]).strip
    else:
      detail = "got " & show(got) & ", want the unknown names"
  Verdict(status: "fact", detail: detail)

func xlmVerdict(got: seq[seq[Cell]]): Verdict =
  # got: the count of names whose write raised, the count of free ones (cell #NAME?), the
  # refused names with `Err.Number` (each behind a space, or empty), what `step` did, what
  # the made-up name did, the accepted names with what the cell showed, how many names the
  # list holds and the count of accepted ones. Every one of the 123 names is tried. The
  # detail reports three groups: refused on write, accepted and what the cell showed, and
  # free.
  var detail = errorText(got)
  if detail.len == 0:
    if got.len == 1 and got[0].len == 8 and got[0][0].kind == ckNumber and
        got[0][1].kind == ckNumber and got[0][6].kind == ckNumber and
        got[0][7].kind == ckNumber:
      detail =
        "refused on write:" & cellText(got[0][2]) & "; accepted, cell showed:" &
        cellText(got[0][5]) & "; " & show(got[0][1]) & " free (#NAME?); " &
        show(got[0][0]) & " refused, " & show(got[0][7]) & " accepted, of " &
        show(got[0][6]) & " Excel 4.0 macro function names in a cell"
      let step = cellText(got[0][3])
      if step == "absent":
        detail.add "; step is not in the list, so the method proves nothing"
      elif step != "refused":
        detail.add "; step was not refused on the write (the cell showed " & step &
          "), so the method proves nothing"
      if cellText(got[0][4]) != "Error 2029":
        detail.add "; the made-up name nimvbaprobe was not free (#NAME?), so the method " &
          "proves nothing"
    else:
      detail = "got " & show(got) & ", want the refused names"
  Verdict(status: "fact", detail: detail)

func errAfterCallVerdict(got: seq[seq[Cell]]): Verdict =
  # got: `Err.Number` after the call that followed a division by zero (error 11).
  var detail = errorText(got)
  if detail.len == 0:
    if got.len == 1 and got[0].len == 1 and got[0][0].kind == ckNumber:
      detail =
        "Err.Number after a library call that followed error 11: " & show(got[0][0])
      detail.add(
        if got[0][0].number == 0: "; the call cleared Err" else: "; Err was kept"
      )
    else:
      detail = "got " & show(got) & ", want Err.Number"
  Verdict(status: "fact", detail: detail)

func hasMeasurements(line: string, start: int, fields: seq[string]): bool =
  var pos = start
  for i, field in fields:
    let label = (if i == 0: "" else: ", ") & field & "="
    let labelLen = skip(line, label, pos)
    let numberStart = pos + labelLen
    var value: float64
    let numberLen =
      if field == "passes":
        let digits = skipWhile(line, Digits, numberStart)
        if digits > skipWhile(line, {'0'}, numberStart): digits else: 0
      else:
        parseFloat(line, value, numberStart)
    if labelLen == 0 or numberLen == 0 or value.classify in {fcNan, fcInf, fcNegInf}:
      return false
    pos += labelLen + numberLen
  pos == line.len

func prefixVerdict(got: seq[seq[Cell]], prefix: string, fields: seq[string]): Verdict =
  let want = "text starting with \"" & prefix & "\""
  if got.len == 1 and got[0].len == 1 and got[0][0].kind == ckString and
      got[0][0].text.startsWith(prefix):
    let line = got[0][0].text
    if fields.len == 0 or hasMeasurements(line, prefix.len, fields):
      return Verdict(status: "ok", detail: line)
    return Verdict(
      status: "FAIL",
      detail: "got " & show(got) & ", want a number for " & fields.join(", "),
    )
  Verdict(status: "FAIL", detail: "got " & show(got) & ", want " & want)

proc verdict*(
    id: string,
    got: seq[seq[Cell]],
    folder: string,
    rowSeconds, markSeconds: float64,
    oneDrive: openArray[string] = [],
): Verdict {.raises: [].} =
  ## Judges what row `id` produced. `folder` is the workbook's folder, which replaces `{f}`
  ## in expected error texts. `rowSeconds` is the time the row took and `markSeconds` the
  ## time it marked around its one slow statement; either may have crossed midnight.
  ## `oneDrive` holds the local OneDrive folders Windows names, for a workbook whose folder
  ## is a web address. An unknown `id` is a `FAIL`.
  let i = rowOf(id)
  if i < 0:
    return Verdict(status: "FAIL", detail: "no row named " & id)
  let row = kitRows[i]
  let e = row.expect
  let caught = errorText(got)
  case e.kind
  of ekValues:
    let d = difference(got, e.cells)
    result =
      if d.len == 0:
        Verdict(status: "ok")
      else:
        Verdict(status: "FAIL", detail: d)
  of ekError:
    let want =
      "ERROR " & $e.number & " " & e.source & ": " & e.text.replace("{f}", folder)
    result =
      if caught == want:
        Verdict(status: "ok")
      else:
        Verdict(status: "FAIL", detail: "got " & show(got) & ", want \"" & want & "\"")
  of ekExcelError:
    result =
      if caught.startsWith("ERROR " & $e.number & " "):
        Verdict(status: "ok", detail: caught)
      else:
        Verdict(
          status: "FAIL",
          detail: "got " & show(got) & ", want Excel's error " & $e.number,
        )
  of ekPlace:
    result = placeVerdict(got, folder, oneDrive)
  of ekDigest:
    result = digestVerdict(id, got)
  of ekVersion:
    let d = difference(got, e.cells)
    result =
      if d.len == 0:
        Verdict(status: "ok")
      elif got.len == 1 and got[0].len == 1 and same(got[0][0], stringCell("first")):
        Verdict(status: "FAIL", detail: "the old DLL is still bound")
      else:
        Verdict(status: "FAIL", detail: d)
  of ekText:
    result = textVerdict(got, e.cells)
  of ekSpecial:
    result = specialVerdict(got)
  of ekPrefix:
    result = prefixVerdict(got, e.text, e.fields)
  of ekCellSwap:
    result = cellSwapVerdict(got)
  of ekFreed:
    result = freedVerdict(got)
  of ekSeconds:
    result = secondsVerdict(got, markSeconds)
  of ekUnknownNames:
    result = namesVerdict(got)
  of ekXlmNames:
    result = xlmVerdict(got)
  of ekErrAfterCall:
    result = errAfterCallVerdict(got)
  if e.timed:
    let s = seconds(markSeconds)
    if e.limit > 0 and s > e.limit and result.status == "ok":
      result = Verdict(
        status: "FAIL", detail: "slow: " & shown(s) & ", limit " & shown(e.limit)
      )
    elif e.limit > 0:
      result.detail.add "; " & shown(s) & " (limit " & shown(e.limit) & ")"
    else:
      result.detail.add "; Excel took " & shown(s) & " (a fact, not judged)"
  if row.kind == rkRisky:
    result.detail.add "; row " & shown(seconds(rowSeconds))
  result.detail.removePrefix("; ")
  # Last, so that what is added above cannot make a detail too long for its cell.
  if result.detail.len > CellChars:
    result.detail.setLen(CellChars - 3)
    result.detail.add "..."
