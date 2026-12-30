## `renderBas` against golden files in tests/golden, built from `ExportInfo` values by hand,
## compared byte for byte. To regenerate them after an intended change, run
## `NIMVBA_UPDATE_GOLDEN=1 nim test tcodegen` and read the diff.
## A build of a fixture library checks that the files appear beside `-o`: not creating the
## output folder fails it, and so does writing for an executable.
## Saw fail first: adding the host label to Excel changed MyLib.bas line 2.
## Emitting the Excel caller check, Range helpers, _Put, or its 32-bit stub for Word
## made word_module report the Excel-only name.
## Saw fail first: leaving a wrapper's `Optional ... = <default>` out, or the Declare of an
## export, changes the golden text, and a block left open fails
## `every_module_closes_its_blocks`; so does a changed or missing Bind message, OneDrive search, `_Put` or `_Unload`.
## Dropping the `\\u` escaping or the UTF-8 repair fails `manifest_is_valid_ascii_json_for_any_doc`. Skipping the keyword check lets
## `keyword.nim` compile.
## A type-suffix token between a Declare name and Lib, or a Declare that ends at the Lib
## string, was not collected: `no_declared_name_is_reserved` passed those spellings.
## Prefixing a local with `nv_` (`freeName`) hides Declare `nv_r` inside Function r:
## `local_names_do_not_hide` fails with `r: local 'nv_r' hides 'nv_r'`.
## A module variable `nv_path` duplicates Declare `nv_path` when the export is `path`.
## Recording a `Cell` element as `float64` gives `summarize` the symbol of a number table
## (`the_example_builds_a_module_and_a_manifest`).
## Without `--skipParentCfg:on` on `nim winFlags`, a checkout nested under another Nim
## project made `build_writes_both_files_beside_the_output` fail: the flags named the outer
## tree's `tools/zigcc`.
## Ignoring the Word define changed MyLib.Word.bas line 2. Defaulting its manifest to
## Excel changed MyLib.Word.json at the host field.
## Without the header check a mismatched module passed. Applying the Excel refusal
## to Word rejected greet, and omitting host validation accepted {"exports":[]}.
## Without trimming before If ready, Use rejected the same folder with a final backslash.
## Removing the drive exception stripped C:\ and removing the join check doubled its slash.
## Rendering other used to raise ValueError. Omitting the folder check let _Use switch
## a bound DLL, and omitting its name check allowed an export to duplicate _Use.
## Without build host validation, bogus compiled at the first export.

import std/[algorithm, assertions, json, os, osproc, sequtils, sets, strutils]
import nimvba/[cell, hosts, registry, selfcheck, types]
import nimvba/codegen
import nimvba/vbanames
from nimvba/vbanames {.all.} import
  Keywords, FolderObjects, WrapperGlobals, ModuleGlobals, WorksheetWrapperGlobals,
  WorksheetModuleGlobals, FolderPathGlobals, WebPathGlobals
import vbakeywords
from ../tools/nimvbacheck/manifest import parseManifest, ManifestError
from ../tools/nimvbacheck/vbamodule import
  Call, Signature, Token, TokenKind, calls, publicProcs, tokens, formatProblems,
  refusalProblems
from ../tools/nimvbacheck/vbamodule {.all.} import bare, declaredNames, namesFromDeclare

# ---------------------------------------------------------------------------
# Golden files
# ---------------------------------------------------------------------------

func param(
    name: string,
    kind: ExportType,
    shape = vsScalar,
    writeBack = false,
    default = "",
    nimType = "",
): ExportParam =
  ExportParam(
    name: name,
    nimType:
      if nimType.len > 0:
        nimType
      else:
        $kind,
    kind: kind,
    shape: shape,
    writeBack: writeBack,
    default: default,
  )

func anExport(
    name: string,
    params: seq[ExportParam],
    form = efFunction,
    doc = "",
    res = etFloat64,
    shape = vsScalar,
    nimType = "",
    cell = false,
): ExportInfo =
  var info = ExportInfo(
    name: name,
    doc: doc,
    form: form,
    params: params,
    hasResult: form != efSub,
    cell: cell or form == efMap,
  )
  if info.hasResult:
    info.resultKind = res
    info.resultShape = shape
    info.resultNimType =
      if nimType.len > 0:
        nimType
      else:
        $res
  info.symbol = name & "_0123abcd"
  info

func goldenExports(): seq[ExportInfo] =
  @[
    anExport(
      "addInts",
      @[param("a", etInt32), param("b", etInt32)],
      res = etInt32,
      doc = "Adds two whole numbers.",
      cell = true,
    ),
    anExport(
      "scaleBy",
      @[
        param("values", etFloat64, vsTable, nimType = "seq[seq[float64]]"),
        param("factor", etFloat64, default = "2"),
      ],
      res = etFloat64,
      shape = vsTable,
      doc = "Multiplies every number.",
      cell = true,
    ),
    anExport(
      "summarize",
      @[param("cells", etFloat64, vsTable, nimType = "seq[seq[Cell]]")],
      shape = vsTable,
      doc = "Counts the numbers; the answer has its own shape.",
      cell = true,
    ),
    anExport(
      "greet",
      @[param("name", etString, vsText)],
      res = etString,
      shape = vsText,
      doc = "Text in, text out.\nSecond line, ends _",
    ),
    anExport(
      "normalizeRows",
      @[param("values", etFloat64, vsTable, writeBack = true)],
      form = efSub,
      doc = "Rewrites the caller's variable.",
    ),
    anExport(
      "twice",
      @[param("c", etFloat64, vsCell, nimType = "Cell")],
      form = efMap,
      shape = vsCell,
    ),
    anExport(
      "typed",
      @[
        param("i", etInt16),
        param("l", etInt64),
        param("n", etInt),
        param("u", etUInt8),
        param("s", etFloat32),
        param("flag", etBool),
        param("label", etString, vsText, default = "\"x\""),
      ],
      res = etInt64,
    ),
    anExport("isIt", @[], res = etBool),
    anExport(
      "combine",
      @[
        param("first", etString, vsList, nimType = "seq[string]"),
        param("second", etFloat64, vsList, nimType = "seq[float64]"),
        param("into", etFloat64, vsList, writeBack = true),
        param("sep", etString, vsText),
      ],
      res = etString,
      shape = vsList,
    ),
    anExport(
      "r",
      @[param("held", etFloat64, vsTable), param("result", etFloat64)],
      res = etFloat32,
    ),
    anExport(
      "longNames",
      @[
        param("theFirstParameterWithAVeryLongName", etFloat64),
        param("theSecondParameterWithAVeryLongName", etFloat64),
        param("theThirdParameterWithAVeryLongName", etFloat64),
        param("theFourthParameterWithAVeryLongName", etFloat64),
      ],
      form = efSub,
    ),
  ]

const goldenDir = currentSourcePath().parentDir / "golden"

block a_headerless_module_is_refused:
  ## Saw fail first: formatProblems accepted a module with no generated header for Excel.
  const bare = "Attribute VB_Name = \"MyLib\"\r\nOption Explicit\r\n"
  for host in VbaHost:
    let problems = formatProblems(bare, "Bare.bas", host)
    doAssert problems.len == 1, $host & " accepted a headerless module"
    doAssert problems[0].line == 2
    doAssert "module header does not match host " & $host in problems[0].message,
      problems[0].message

block module_host_and_refusals:
  ## Saw fail first: rendering the Access module raised ValueError.
  for host in VbaHost:
    let data = renderBas("MyLib", goldenExports(), host = host)
    let m = parseManifest(renderManifest("MyLib", goldenExports(), host), "MyLib.json")
    doAssert m.host == host, "wrong manifest host for " & $host
    doAssert formatProblems(data, "MyLib.bas", host).len == 0
    let p = publicProcs(data).filterIt(it.name == "greet")[0]
    doAssert toSeq(refusalProblems(data, p.line, p.name, host, true)).len == 0,
      "wrong refusal for " & $host
    for mismatch in VbaHost:
      if mismatch != host:
        doAssert formatProblems(data, "MyLib.bas", mismatch).len == 1,
          $mismatch & " accepted a " & $host & " header"
        if host == vhExcel or mismatch == vhExcel:
          let problem =
            toSeq(refusalProblems(data, p.line, p.name, mismatch, true)).join
          doAssert "worksheet cell" in problem,
            "accepted refusal rules for " & $mismatch
          if host == vhExcel:
            doAssert "in " & spec(mismatch).program in problem, problem

block supplied_folder:
  let text = renderBas("Kit", [], host = vhOther)
  doAssert ", for this program." in text, "missing other header"
  doAssert "needs a 64-bit version of this program" in text, "wrong 32-bit target"
  doAssert "Private nvs_folder As String" in text, "no private folder"
  doAssert "Public Sub Kit_Use(ByVal folder As String)\r\n" &
    "    If Right$(folder, 1) = \"\\\" And Not (folder Like \"[A-Za-z]:\\\") Then\r\n" &
    "        folder = Left$(folder, Len(folder) - 1)\r\n    End If\r\n    If ready Then" in
    text,
    "Use must trim one trailing backslash before binding or comparing, except at a drive root"
  doAssert "    If ready Then\r\n" &
    "        If StrComp(folder, nvs_folder, vbTextCompare) <> 0 Then Err.Raise 20001, " &
    "\"Kit\", \"Call Kit_Unload before changing the folder for Kit.dll.\"\r\n" &
    "    Else\r\n        nvs_folder = folder\r\n    End If\r\nEnd Sub" in text,
    "Use must keep the bound folder and reject a change"
  doAssert "Public Sub Kit_Use(ByVal folder As Variant)" in text, "no 32-bit Use stub"
  doAssert "nvl_path = nvs_folder\r\n" &
    "    If Right$(nvl_path, 1) <> \"\\\" Then nvl_path = nvl_path & \"\\\"\r\n" &
    "    nvl_path = nvl_path & \"Kit.dll\"" in text,
    "Bind must join the DLL name with one backslash even at a drive root"
  doAssert "Kit.dll cannot be located: call Kit_Use \"\"<folder>\"\"" in text,
    "missing Use instructions"
  for required in [
    "If Not (nvl_path Like \"[A-Za-z]:\\*\" Or nvl_path Like \"\\\\*\") " &
      "Then Err.Raise 20001, \"Kit\", LocationText(nvl_path)",
    "If Len(nvl_path) >= 260 Then Err.Raise 20001",
    "GetFileAttributesW(StrPtr(nvl_path))",
    "If nvl_bound <> 0 And nvl_bound <> nvl_dll Then",
    "Kit.dll was not found in the specified folder", "Move Kit.dll to a shorter folder",
    "Restart this program.", "Close this program to free it.",
  ]:
    doAssert required in text, "missing " & required
  for unwanted in [
    "beside this", "save this", "and open the", "OneDrive", "http", "APPDATA"
  ]:
    doAssert unwanted notin text, "unexpected " & unwanted

block use_name_is_reserved_only_with_the_setter:
  let clash = [anExport("kit_USE", @[])]
  doAssert "kit_USE(" in renderBas("Kit", clash)
  doAssertRaises ValueError:
    discard renderBas("Kit", clash, host = vhOther)

block required_manifest_host:
  for (content, reason) in [
    ("""{"exports":[]}""", "is missing"),
    ("""{"exports":[],"host":false}""", "is not text"),
    (
      """{"exports":[],"host":"bogus"}""",
      "expected excel, word, access, powerpoint, outlook or other",
    ),
  ]:
    try:
      discard parseManifest(content, "Bad.json")
      doAssert false, "accepted " & content
    except ManifestError as e:
      doAssert "host" in e.msg and reason in e.msg, e.msg

proc checkGolden(file, text: string) =
  let path = goldenDir / file
  if existsEnv("NIMVBA_UPDATE_GOLDEN"):
    writeFile(path, text)
  let want = readFile(path)
  if text != want:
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
      doAssert a == b,
        file & " line " & $(i + 1) & ": got '" & a & "', golden '" & b & "'"
    doAssert false, file & " differs in line ends"

# ---------------------------------------------------------------------------
# Names a generated local must not hide
# ---------------------------------------------------------------------------

type VbaProc = object
  name: string
  params: seq[string]
  locals: seq[string]
  calls: seq[string]

func logicalLines(text: string): seq[string] =
  var current = ""
  for raw in text.splitLines:
    let line = raw.strip
    if line.endsWith(" _"):
      if current.len > 0:
        current.add " "
      current.add line[0 ..< line.len - 2].strip
    else:
      if current.len > 0:
        current.add " "
      current.add line
      if current.len > 0:
        result.add current
      current = ""

func identAt(s: string, i: var int): string =
  let start = i
  while i < s.len and s[i] in IdentChars:
    inc i
  if i > start:
    result = s.substr(start, i - 1)

func namesOfDim(line: string): seq[string] =
  ## Names in `Dim a As Long, b(0 To 1) As String` or `Const a = 1, b = 2`.
  var i = 0
  while i < line.len and line[i] != ' ':
    inc i
  while i < line.len:
    while i < line.len and line[i] in {' ', ','}:
      inc i
    if i >= line.len:
      break
    let name = identAt(line, i)
    if name.len == 0:
      break
    result.add name
    let asAt = line.find(" As ", i)
    let comma = line.find(',', i)
    if comma >= 0 and (asAt < 0 or comma < asAt):
      i = comma + 1
    elif asAt >= 0:
      i = asAt + 4
      while i < line.len and line[i] != ',':
        inc i
    else:
      break

func paramsOf(signature: string): seq[string] =
  let open = signature.find('(')
  let close = signature.rfind(')')
  if open < 0 or close < open:
    return
  var i = open + 1
  while i < close:
    while i < close and signature[i] in {' ', ','}:
      inc i
    let rest = signature.substr(i, close - 1)
    var skip = 0
    for word in ["Optional ", "ByVal ", "ByRef "]:
      if rest.startsWith(word):
        skip = word.len
        break
    i += skip
    let name = identAt(signature, i)
    if name.len == 0:
      break
    result.add name
    let comma = signature.find(',', i)
    if comma < 0 or comma > close:
      break
    i = comma + 1

func procStart(line: string): string =
  for kind in ["Sub ", "Function "]:
    for vis in ["Public ", "Private ", ""]:
      let head = vis & kind
      if line.startsWith(head):
        var i = head.len
        return identAt(line, i)

func nvCalls(line: string): seq[string] =
  var i = 0
  while i + 3 < line.len:
    let at = line.find("nv_", i)
    if at < 0:
      break
    if at > 0 and line[at - 1] in IdentChars:
      i = at + 3
      continue
    var j = at + 3
    if j < line.len and line[j] in Letters:
      let name = identAt(line, j)
      if j < line.len and line[j] == '(':
        result.add "nv_" & name
    i = at + 3

func sameName(a, b: string): bool =
  cmpIgnoreCase(a, b) == 0

func errClearProblem(text: string): string =
  ## An `Err.Number` read under `On Error Resume Next` needs an `Err.Clear` after that
  ## `Resume Next` and before the read, so a caller's stale error is not the result.
  var where = ""
  var resumeNext = false
  var cleared = false
  for line in logicalLines(text):
    if line.startsWith("End Sub") or line.startsWith("End Function"):
      where = ""
      resumeNext = false
      continue
    let started = procStart(line)
    if started.len > 0 and not line.startsWith("Declare ") and " Declare " notin line:
      where = started
      resumeNext = false
      cleared = false
      continue
    if line.startsWith("On Error Resume Next"):
      resumeNext = true
      cleared = false
      continue
    if line.startsWith("On Error"):
      resumeNext = false
      continue
    if "Err.Clear" in line:
      cleared = true
    if resumeNext and "Err.Number" in line and not cleared:
      return where & ": Err.Number under Resume Next without Err.Clear"
  ""

func nameProblem(text: string): string =
  ## "" when module-level names are unique, each procedure's names are unique, no local
  ## equals a module-level name or any parameter, and every `nv_<x>(` call is a Declare
  ## not hidden by a parameter or local of that procedure.
  let reserved = keywordNames(text)
  if reserved.len > 0:
    return "'" & reserved[0] & "' is a VBA keyword"
  var moduleNames, declares, parameters: seq[string]
  var procs: seq[VbaProc]
  var inProc = false
  var depth = 0
  var skipElse = false
  var skipAt = 0
  for line in logicalLines(text):
    if line.startsWith("#If"):
      inc depth
      continue
    if line.startsWith("#Else") and not line.startsWith("#ElseIf"):
      skipElse = true
      skipAt = depth
      continue
    if line.startsWith("#End If"):
      if skipElse and depth == skipAt:
        skipElse = false
      if depth > 0:
        dec depth
      continue
    if skipElse:
      continue
    if line.len == 0 or line[0] == '\'' or line.startsWith("Attribute ") or
        line[0] == '#':
      continue
    if line.startsWith("End Sub") or line.startsWith("End Function"):
      inProc = false
      continue
    let started = procStart(line)
    if started.len > 0 and not line.startsWith("Declare ") and " Declare " notin line:
      inProc = true
      var body = VbaProc(name: started, params: paramsOf(line))
      procs.add body
      moduleNames.add started
      parameters.add body.params
      continue
    if " Declare " in line and " Function " in line:
      let mark = line.find(" Function ")
      var i = mark + " Function ".len
      let name = identAt(line, i)
      moduleNames.add name
      declares.add name
      continue
    if not inProc and (
      line.startsWith("Private ") or line.startsWith("Public ") or
      line.startsWith("Dim ") or line.startsWith("Const ")
    ):
      moduleNames.add namesOfDim(line)
      continue
    if inProc and procs.len > 0 and
        (line.startsWith("Dim ") or line.startsWith("Const ")):
      procs[^1].locals.add namesOfDim(line)
    if inProc and procs.len > 0:
      procs[^1].calls.add nvCalls(line)
  func seen(names: seq[string], where: string): string =
    for i, name in names:
      for other in names.toOpenArray(0, i - 1):
        if sameName(name, other):
          return where & ": '" & name & "' and '" & other & "'"
  let dup = seen(moduleNames, "module")
  if dup.len > 0:
    return dup
  for body in procs:
    var own = @[body.name]
    own.add body.params
    own.add body.locals
    let dupProc = seen(own, body.name)
    if dupProc.len > 0:
      return dupProc
    for local in body.locals:
      for name in moduleNames:
        if sameName(local, name):
          return body.name & ": local '" & local & "' hides '" & name & "'"
      for name in parameters:
        if sameName(local, name):
          return body.name & ": local '" & local & "' hides parameter '" & name & "'"
    for call in body.calls:
      var declared = false
      for name in declares:
        if sameName(name, call):
          declared = true
      if not declared:
        return body.name & ": " & call & "( is not a Declare"
      for name in body.params:
        if sameName(name, call):
          return body.name & ": " & call & "( hides Declare"
      for name in body.locals:
        if sameName(name, call):
          return body.name & ": " & call & "( hides Declare"
  var i = 0
  while i < text.len:
    let at = text.find("StrPtr(", i)
    if at < 0:
      break
    var j = at + 7
    if j < text.len and text[j] in Letters:
      discard identAt(text, j)
      if j < text.len and text[j] == ')':
        i = j + 1
        continue
    return "StrPtr( is not a plain variable name"
  let stale = errClearProblem(text)
  if stale.len > 0:
    return stale
  ""

proc assertClean(label, text: string) =
  let problem = nameProblem(text)
  doAssert problem.len == 0, label & ": " & problem

proc hostileExports(): seq[seq[ExportInfo]] =
  const stems = [
    "r", "held", "text", "path", "result", "upper", "rows", "columns", "bound", "dll",
    "stale", "buffer", "folder", "name", "value", "code", "i", "a", "b", "left", "nv_r",
    "nvl_r", "IsList", "LoadLibraryW", "Bind", "ready",
  ]
  var one: seq[ExportInfo]
  for stem in stems:
    let bare = anExport(stem, @[], res = etFloat32)
    if exportNameProblem(bare, "MyLib").len == 0:
      one.add bare
      result.add @[bare]
    let withHeld = anExport(
      stem,
      @[
        param("held", etFloat64, vsTable),
        param("result", etFloat64),
        param("text", etString, vsText),
      ],
      res = etFloat32,
    )
    if exportNameProblem(withHeld, "MyLib").len == 0:
      result.add @[withHeld]
  if one.len > 0:
    result.add one
  result.add goldenExports()

block readme_names_only_the_examples_there_are:
  # Saw fail first: with the section that lists the removed examples still in README.md.
  let readme = readFile(currentSourcePath().parentDir.parentDir / "README.md")
  for gone in [
    "examples/basic", "examples/arrays", "examples/ranges", "examples/worksheet",
    "nimble example_basic",
  ]:
    doAssert gone notin readme, gone
  doAssert "examples/mylib" in readme

block no_declared_name_is_reserved:
  # The three forms the keyword list is proven for: a variable or constant, a parameter, a
  # procedure or Declare. Every other declaring form (labels, Type and Enum names and
  # members, the module name, events, conditional constants) is left to Excel's compile.
  # Saw fail first: without the keyword check of `nameProblem`; with `Dim v` of
  # MyLib_Usage.bas renamed `Dim local`; with the type suffix left on the name, every case
  # written with `$`, `%`, `!`, `#` or `@`; with a `.bas` file declaring `Dim local` put
  # under tests/, which no hand-kept list named; with the walk matching no file; with a
  # type-suffix token between a Declare name and Lib (`foo&` and its parameter, `local&`,
  # `local^`, and a spaced `$%&!#@^`); with `Declare Sub local Lib "a"` ending at the Lib
  # string. `Declare Sub local Lib "a" Alias "x"` was already collected (a token follows
  # the Lib string) and is planted so that stays true.
  const planted = [
    "Private Declare PtrSafe Function Local Lib \"a\" () As Long",
    "Private Declare PtrSafe Sub f Lib \"a\" (ByRef local As Long)",
    "Private local As Long", "Public Sub S(ByVal LOCAL As Long)\nEnd Sub",
    "Public Sub S()\n    Dim a As Long, local As Long\nEnd Sub",
    "Public Function local() As Long\nEnd Function",
    "Private Declare PtrSafe Function local$ Lib \"a\" ()",
    "Public Sub S(ByVal local%)\nEnd Sub", "Private Const local# = 1",
    "Public Function local!()\nEnd Function",
    "Declare Function foo& Lib \"a\" (ByVal local As Long)",
    "Declare Function local& Lib \"a\" ()", "Declare Function local^ Lib \"a\" ()",
    "Declare Sub local Lib \"a\"", "Declare Sub local Lib \"a\" Alias \"x\"",
  ]
  for text in planted:
    doAssert nameProblem(text) == "'local' is a VBA keyword", text
  for suffix in "$%&!#@^":
    let text = "Public Sub S()\n    Dim local" & suffix & "\nEnd Sub"
    doAssert nameProblem(text) == "'local' is a VBA keyword", text
  for suffix in "$%&!#@^":
    let text = "Declare Function local " & suffix & " Lib \"a\" ()"
    doAssert nameProblem(text) == "'local' is a VBA keyword", text
  let root = currentSourcePath().parentDir.parentDir
  var files: seq[string]
  for folder in ["examples", "tests"]:
    for file in walkDirRec(root / folder):
      if file.endsWith(".bas"):
        files.add file
  files.sort()
  doAssert root / "examples" / "mylib" / "MyLib_Usage.bas" in files
  doAssert root / "tests" / "golden" / "MyLib.bas" in files
  for file in files:
    let reserved = keywordNames(readFile(file))
    doAssert reserved.len == 0, relativePath(file, root) & ": " & reserved.join(", ")

block local_names_do_not_hide:
  for batch in hostileExports():
    assertClean(batch[0].name, renderBas("MyLib", batch))

# ---------------------------------------------------------------------------
# Blocks left open
# ---------------------------------------------------------------------------

func withoutComment(line: string): string =
  ## `line` up to its comment. A `'` inside a string literal starts none.
  var inString = false
  for i, c in line:
    if c == '"':
      inString = not inString
    elif c == '\'' and not inString:
      return line.substr(0, i - 1)
  line

func blockProblem(text: string): string =
  ## "" when every block opener has its closer and they nest: `If`, `For`, `Do`, `While`,
  ## `Select Case`, `With`, `Sub`, `Function` and `#If`. A single-line `If` opens nothing.
  var open: seq[string]
  var procName = "module"
  for line in logicalLines(text):
    var words = withoutComment(line).toLowerAscii.splitWhitespace
    if words.len > 0 and words[0] in ["public", "private"]:
      words.delete(0)
    if words.len == 0:
      continue
    let next =
      if words.len > 1:
        words[1]
      else:
        ""
    var opens, closes, within = ""
    case words[0]
    of "if":
      if words[^1] == "then":
        opens = "if"
    of "#if", "for", "do", "while", "with", "sub", "function":
      opens = words[0]
    of "select":
      if next == "case":
        opens = "select"
    of "next":
      closes = "for"
    of "loop":
      closes = "do"
    of "wend":
      closes = "while"
    of "end":
      if next in ["if", "select", "with", "sub", "function"]:
        closes = next
    of "#end":
      closes = "#" & next
    of "else", "elseif":
      within = "if"
    of "#else", "#elseif":
      within = "#if"
    else:
      discard
    let top =
      if open.len > 0:
        open[^1]
      else:
        "nothing"
    if within.len > 0 and top != within:
      return procName & ": '" & line & "' is not inside " & within
    if closes.len > 0:
      if top != closes:
        return procName & ": '" & line & "' while " & top & " is open"
      discard open.pop()
      if closes in ["sub", "function"]:
        procName = "module"
    if opens.len > 0:
      if opens in ["sub", "function"]:
        if "sub" in open or "function" in open:
          return procName & ": '" & line & "' inside a procedure"
        procName = procStart(line)
      open.add opens
  if open.len > 0:
    return procName & ": unclosed " & open[^1]

func demoOf(text: string): string =
  ## The lines of `Sub Demo()` through its `End Sub`.
  var inside = false
  for line in text.splitLines:
    if line == "Sub Demo()":
      inside = true
    if inside:
      result.add line & "\n"
      if line == "End Sub":
        break

block the_demo_is_one_text_and_calls_what_exists:
  # The example's README shows the `Demo` in MyLib_Usage.bas. Renaming it there failed here.
  # Saw fail first: with an old `Demo` in that README; then, one at a time, without the
  # usage module's `End Sub`, with an `If` left open, with another error line in the README,
  # with `addInt` for `addInts`, with one argument to `addInts` and with `isIt` only
  # declared (no call of it).
  # `Evaluate` is VBA's own. Leaving it out of `vbaWords` failed with
  # "Demo uses Evaluate, which MyLib.bas does not declare".
  let root = currentSourcePath().parentDir.parentDir
  let usage = readFile(root / "examples" / "mylib" / "MyLib_Usage.bas")
  let demo = demoOf(usage)
  doAssert demo.endsWith("End Sub\n"), "MyLib_Usage.bas has no whole Demo"
  doAssert blockProblem(usage) == "", blockProblem(usage)
  let
    file = "examples/mylib/README.md"
    text = readFile(root / file)
  doAssert demoOf(text) == demo, file & ": its Demo is not that of MyLib_Usage.bas"
  doAssert "Error 20003: greet: name is empty" in text,
    file & ": the error line is not shown"
  # Every name that is not VBA's own is a Public procedure of the generated module.
  const vbaWords = [
    "Sub", "Demo", "End", "Dim", "v", "As", "Variant", "Range", "Debug", "ChrW", "On",
    "Error", "Resume", "Next", "GoTo", "Err", "Evaluate",
  ]
  let procs = publicProcs(readFile(goldenDir / "MyLib.bas"))
  var names: seq[string]
  for p in procs:
    names.add p.name
  let found = calls(usage, "MyLib", names)
  for line in demo.splitLines:
    let words = tokens(withoutComment(line))
    for i, t in words:
      if t.kind == tkWord and t.text notin vbaWords and
          (i == 0 or words[i - 1].text != "."):
        doAssert t.text in names,
          "Demo uses " & t.text & ", which MyLib.bas does not declare"
        doAssert found.anyIt(it.name == t.text), "no call of " & t.text & " was seen"
  for call in found:
    for p in procs:
      if p.name == call.name:
        doAssert call.args >= p.minArgs and call.args <= p.maxArgs,
          call.name & " is called with " & $call.args & " arguments: " & p.text

block exports_named_like_vba_syntax_are_not_called_by_that_syntax:
  # A library may export `alias`, `error`, `lib`, `ptrsafe` and `step`.
  # Saw fail first: before `calls` knew these uses, the first assertion listed `Error` of
  # `On Error` and `Step` of the `For` headers as calls. A `Declare` was already skipped
  # as a declaration; without "Declare" among the heads, `Lib` and `Alias` are listed.
  # Then, one at a time: without the `On` or `On Local` test, without `forStep`, or with
  # its keyword accepted after any token, an operator word, a spaced suffix or a member's
  # `!`, or with `To` counted outside a `For`; without the `Error` statement's exception,
  # or with it taken anywhere, for any count or for `MyLib.error`; and without a line
  # number counting as a statement's start.
  var bas = ""
  for name in ["alias", "error", "lib", "ptrsafe", "step"]:
    bas.add "Public Function " & name & "(ByVal a As Long) As Long\nEnd Function\n"
  var names: seq[string]
  for p in publicProcs(bas):
    names.add p.name
  const syntax = """
#If VBA7 Then
Private Declare PtrSafe Function F Lib "k" Alias "G" (ByVal a As Long) As Long
Public Declare PtrSafe Sub S Lib "k" Alias "T" ()
#Else
Declare Sub U Lib "k" Alias "V" ()
#End If
Sub Syntax()
    On Error GoTo failed
    On Error Resume Next
    On Local Error GoTo 0
    If a Then On Error GoTo 0
    For i = 1 To 9 Step 2
    For i = 9 To 1 Step -1: Next
    For i = f(1) To (n) step (2)
    For i = a(1) To 9& Step 1
    For i = 1# To 2! Step .5
    For i = 1 To rs!n Step 2
    For i = &H1 To &HF& Step n
    If a Then For i = 1 To 3 Step 1: Next
10  For i = 1 To "9" Step 2
    Error 5
    Error (vbObjectError + 1)
    Error(5)
    If a Then Error 5 Else Error 6
20  Error 5
    msg = Error$(5)
End Sub
"""
  let none = calls(syntax, "MyLib", names)
  doAssert none.len == 0, $none
  const real = """
Sub Real()
    x = MyLib.step(2)
    MyLib.error 1
    Call error(1)
    error 1, 2
    error number:=1
    x = error(1)
    error
    x = alias(1) + lib(1, 2) + ptrsafe()
    step 2
    For i = step To step(3)
    For i = 1 To step Step step(1, 2)
    For i = 1 To a + step(1) Step 2
    For i = 1 To rs!step Step 2
    For i = 1 To n & step(1)
    For i = 1 To f(a, step(1)) Step 2
    If a Then error 1, 2 Else alias 1
30  step 1, 2
    Debug.Print m.To n step
End Sub
"""
  let found = calls(real, "MyLib", names).mapIt((it.line, it.name, it.args))
  doAssert found ==
    @[
      (2, "step", 1),
      (3, "error", 1),
      (4, "error", 1),
      (5, "error", 2),
      (6, "error", 1),
      (7, "error", 1),
      (8, "error", 0),
      (9, "alias", 1),
      (9, "lib", 2),
      (9, "ptrsafe", 0),
      (10, "step", 1),
      (11, "step", 0),
      (11, "step", 1),
      (12, "step", 0),
      (12, "step", 2),
      (13, "step", 1),
      (14, "step", 0),
      (15, "step", 1),
      (16, "step", 1),
      (17, "error", 2),
      (17, "alias", 1),
      (18, "step", 2),
      (19, "step", 0),
    ], $found

block block_check_finds_planted_faults:
  for (text, want) in [
    ("Sub S()\n    If a Then\nEnd Sub", "S: 'End Sub' while if is open"),
    ("Sub S()\n    Next i\nEnd Sub", "'Next i' while sub is open"),
    ("Sub S()\n    For i = 1 To 2\n    Loop\nEnd Sub", "'Loop' while for is open"),
    ("Sub S()\n    Else\nEnd Sub", "'Else' is not inside if"),
    ("Sub S()\n    ElseIf a Then\nEnd Sub", "is not inside if"),
    ("#Else", "'#Else' is not inside #if"),
    ("#If Win64 Then\nSub S()\nEnd Sub", "module: unclosed #if"),
    ("Sub S()\n    Do While a", "S: unclosed do"),
    ("Sub S()\n    While a\nEnd Sub", "while while is open"),
    ("Sub S()\n    With a\nEnd Sub", "while with is open"),
    ("Sub S()\n    Select Case a\nEnd Sub", "while select is open"),
    (
      "Private Function F()\nPublic Sub S()\nEnd Sub\nEnd Function",
      "inside a procedure",
    ),
    ("Sub S()\n    If a Then ' note\nEnd Sub", "while if is open"),
    ("Sub S()\n    If a And _\n        b Then\nEnd Sub", "while if is open"),
  ]:
    let problem = blockProblem(text)
    doAssert want in problem, text & "\ngave: " & problem
  const sound = """
#If Win64 Then
Private Declare PtrSafe Function F Lib "k" () As Long
Public Sub S()
    If a Then b = "x'" Else b = 2
    If a = "Then" Then Exit Sub
    If a = "it's" Then
    End If
    ' If a Then
    ' a comment that goes on _
    If a Then
    x = "For Next ' If a Then"
    If a Then
    ElseIf b Then
    Else
    End If
    For Each v In w
        Do While a
        Loop
    Next v
    While a
    Wend
    With a
        Select Case b
        Case Else
        End Select
    End With
End Sub
#Else
Public Function G() As Variant
End Function
#End If
"""
  doAssert blockProblem(sound) == "", blockProblem(sound)

block every_module_closes_its_blocks:
  ## Saw fail first: `RangeValues` without the `End If` of its `Areas` check fails with
  ## `RangeValues: 'End Function' while if is open`.
  let scalars =
    @[anExport("addInts", @[param("a", etInt32), param("b", etInt32)], res = etInt32)]
  var batches = hostileExports()
  batches.add scalars
  for batch in batches:
    let problem = blockProblem(renderBas("MyLib", batch))
    doAssert problem.len == 0, batch[0].name & ": " & problem

func conditionalBranch(text, head: string, wantElse: bool): string =
  ## The body of the first `#If` line starting with `head`, or of its `#Else`.
  ## Nested `#If` blocks stay in the branch that contains them.
  var depth = 0
  var target = 0
  var capturing = false
  for raw in text.splitLines:
    let line = raw.strip
    if line.startsWith("#If"):
      inc depth
      if target == 0 and line.startsWith(head):
        target = depth
        capturing = not wantElse
    elif line.startsWith("#Else") and not line.startsWith("#ElseIf") and depth == target:
      capturing = wantElse
    elif line.startsWith("#End If"):
      if depth == target:
        break
      if depth > 0:
        dec depth
    elif capturing:
      if result.len > 0:
        result.add "\n"
      result.add line

func publicProcNames(text: string): seq[string] =
  for line in logicalLines(text):
    if line.startsWith("Public Function ") or line.startsWith("Public Sub "):
      result.add procStart(line)

func elseProblem(text: string, program = "Excel"): string =
  ## "" when the `#Else` of `#If Win64` is only Variant stubs that raise 20001, with no
  ## `LongLong`, `LongPtr`, `PtrSafe` or `Declare`, and the same public names as `#If`.
  let win = conditionalBranch(text, "#If Win64", false)
  let other = conditionalBranch(text, "#If Win64", true)
  if other.len == 0:
    return "no #Else for #If Win64"
  for banned in ["LongLong", "LongPtr", "PtrSafe", "Declare"]:
    if banned in other:
      return "#Else contains " & banned
  let target =
    if program == "this program":
      "a 64-bit version of this program"
    else:
      "64-bit " & program
  let message = "MyLib.dll is a 64-bit library and needs " & target & " for Windows."
  if message notin other:
    return "missing 20001 text"
  let want = publicProcNames(win)
  if want.len == 0:
    return "no public procedure under #If Win64"
  var name = ""
  var signature = ""
  var body: seq[string] = @[]
  var seen: seq[string]
  for line in logicalLines(other):
    if line.startsWith("Public Function ") or line.startsWith("Public Sub "):
      name = procStart(line)
      signature = line
      body = @[]
      for kind in [
        " As Long", " As Double", " As String", " As Integer", " As Single",
        " As Boolean", " As Range", " As Byte",
      ]:
        if kind in line:
          return name & " stub is not all Variant"
      if "(" in line and "()" notin line and "As Variant" notin line:
        return name & " stub parameter is not Variant"
      if line.startsWith("Public Function ") and not line.endsWith("As Variant"):
        return name & " stub result is not Variant"
    elif line.startsWith("End Function") or line.startsWith("End Sub"):
      var statements: seq[string]
      for statement in body:
        if statement.len > 0 and statement[0] != '\'':
          statements.add statement
      if statements.len != 1 or not statements[0].startsWith("Err.Raise 20001,") or
          message notin statements[0]:
        return name & " does not only raise 20001"
      seen.add name
      name = ""
    elif name.len > 0:
      body.add line
  if seen.len != want.len:
    return "public names differ: " & $seen.len & " stubs, " & $want.len & " procedures"
  for procName in want:
    var found = false
    for got in seen:
      if sameName(got, procName):
        found = true
    if not found:
      return procName & " has no 32-bit stub"
  if "Optional" notin other:
    return "Optional was dropped"
  ""

block thirty_two_bit_excel_raises_20001:
  ## Saw fail first: the only `#Else` is the self-check bit label, so this fails with
  ## `missing 20001 text`.
  let problem = elseProblem(renderBas("MyLib", goldenExports()))
  doAssert problem.len == 0, problem

func win64Lines(text: string): seq[string] =
  var on = false
  for line in logicalLines(text):
    if line.startsWith("#If"):
      on = true
      continue
    if line.startsWith("#Else"):
      break
    if on:
      result.add line

func bodyOf(lines: seq[string], name: string): seq[string] =
  var inside = false
  for line in lines:
    if not inside:
      if procStart(line) == name and " Declare " notin line:
        inside = true
    elif line.startsWith("End Sub") or line.startsWith("End Function"):
      return
    else:
      result.add line
  doAssert false, "no procedure " & name

block unload_keeps_the_supplied_folder:
  let lines = logicalLines(renderBas("Kit", [], host = vhOther))
  let unload = bodyOf(lines, "Kit_Unload")
  doAssert "ready = False" in unload, "Unload left the DLL bound"
  doAssert "nvs_folder" notin unload.join, "Unload changed the supplied folder"

func isDllCall(line: string): bool =
  ## A call of a generated Declare: `nv_<export>(` or `nvs_selfcheck(`.
  if "nvs_selfcheck(" in line:
    return true
  var i = 0
  while i < line.len:
    let at = line.find("nv_", i)
    if at < 0:
      return false
    if at == 0 or line[at - 1] notin IdentChars:
      var j = at + 3
      if j < line.len and line[j] in Letters:
        discard identAt(line, j)
        if j < line.len and line[j] == '(':
          return true
    i = at + 3
  false

func indexOf(body: seq[string], needle: string): int =
  for i, line in body:
    if needle in line:
      return i
  -1

block a_declare_that_raises_453_binds_again_and_repeats_once:
  ## Saw fail first: before the handler, this fails on
  ## `Declare call in addInts is not an assignment under the handler`.
  ## A cell function (`addInts`, `twice`) uses the same handler as any other wrapper.
  const replaced =
    "MyLib.dll was replaced while Excel ran and VBA still holds the " &
    "old copy. Close Excel and open the workbook again."
  const forms = [
    ("addInts", 1, "addInts"),
    ("scaleBy", 2, "scaleBy"),
    ("summarize", 2, "summarize"),
    ("greet", 1, "greet"),
    ("normalizeRows", 1, "normalizeRows"),
    ("twice", 2, "twice"),
    ("typed", 1, "typed"),
    ("isIt", 1, "isIt"),
    ("combine", 0, ""),
    ("nvc_combine", 1, "combine"),
    ("r", 2, "r"),
    ("longNames", 1, "longNames"),
    ("MyLib_SelfCheck", 1, "MyLib_SelfCheck"),
  ]
  let text = renderBas("MyLib", goldenExports())
  let lines = win64Lines(text)
  for form in forms:
    let body = bodyOf(lines, form[0])
    var calls = 0
    for i, line in body:
      if not isDllCall(line):
        continue
      inc calls
      doAssert line.startsWith("nvl_c = "),
        "Declare call in " & form[0] & " is not an assignment under the handler"
      doAssert i > 0 and body[i - 1] == "On Error GoTo nvl_stale" and i + 1 < body.len and
        body[i + 1] == "On Error GoTo 0",
        "On Error GoTo 0 missing after the Declare in " & form[0] &
          ": handler left active"
      doAssert "Fail " notin line and "NeedsVariable" notin line and
        "RangeValues" notin line and "Err.Raise" notin line,
        "handler in " & form[0] & " covers more than the Declare"
    doAssert calls == form[1], form[0] & " has " & $calls & " Declare calls"
    if form[1] == 0:
      doAssert "On Error" notin body, form[0] & " has a handler and no Declare"
      continue
    var labels: seq[string]
    for line in body:
      if line.len > 1 and line[^1] == ':' and ' ' notin line:
        doAssert line notin labels, "label '" & line & "' twice in " & form[0]
        labels.add line
    doAssert labels == @["nvl_stale:"], form[0] & " labels: " & labels.join(" ")
    let at = indexOf(body, "nvl_stale:")
    doAssert at > 0 and body[at - 1].startsWith("Exit "),
      "successful call in " & form[0] & " falls into the handler"
    doAssert body[at + 1] == "nvs_Again nvl_n, \"" & form[2] & "\"",
      form[0] & " does not retry as " & form[2]
    doAssert body[at + 2] == "Resume", form[0] & " does not Resume"
  let scale = bodyOf(lines, "scaleBy")
  doAssert indexOf(scale, "RangeValues") < indexOf(scale, "On Error GoTo nvl_stale"),
    "RangeValues in scaleBy is under the handler"
  doAssert indexOf(scale, "Fail ") > indexOf(scale, "On Error GoTo 0"),
    "Fail in scaleBy is under the handler"
  let greet = bodyOf(lines, "greet")
  doAssert indexOf(greet, "cannot be used in a cell") <
    indexOf(greet, "On Error GoTo nvl_stale"),
    "cell refusal in greet is under the handler"
  let writeBack = bodyOf(lines, "normalizeRows")
  doAssert indexOf(writeBack, "NeedsVariable") <
    indexOf(writeBack, "On Error GoTo nvl_stale"),
    "NeedsVariable in normalizeRows is under the handler"
  let again = bodyOf(lines, "nvs_Again")
  let not453 = indexOf(
    again, "If Err.Number <> 453 Then Err.Raise Err.Number, Err.Source, Err.Description"
  )
  let second = indexOf(again, "If nvl_tries > 0 Then")
  let armed = indexOf(again, "nvl_tries = 1")
  let marked = indexOf(again, "ready = False")
  let bound = indexOf(again, "Bind")
  doAssert not453 >= 0,
    "other errors are not re-raised with number, source and description"
  doAssert second > not453 and "Err.Raise 20001, \"MyLib\"" in again[second] and
    replaced in again[second],
    "a second 453 does not raise 20001 with the replaced text"
  doAssert armed > second, "the counter is not set, so a second 453 does not raise"
  doAssert marked > armed, "retry does not mark the module not ready before Bind"
  doAssert bound > marked and again[bound] == "Bind", "retry does not run Bind"
  doAssert "ByRef nvl_tries As Long" in text,
    "the retry counter is not ByRef, so a second 453 does not raise"
  doAssert "Private Sub nvs_Again(ByRef nvl_tries As Long, ByVal nvl_proc As String)" in
    text, "nvs_Again parameters have no reserved prefix"
  const known = [
    "Bind", "LocationText", "MissingText", "TooLongText", "LoadText", "OtherCopyText",
    "StaleText", "OneDriveDll", "UrlDecode", "Fail", "RangeValues", "NeedsVariable",
    "IsList",
  ]
  for line in lines:
    if line.startsWith("Private Sub ") or line.startsWith("Private Function "):
      let name = procStart(line)
      if name notin known:
        doAssert name.startsWith("nv_") or name.startsWith("nvc_") or
          name.startsWith("nvs_"), "procedure " & name & " has no reserved prefix"
    if line.startsWith("Dim "):
      for name in namesOfDim(line):
        if name.len > 0 and name[0] in Letters:
          doAssert name.startsWith("nvl_"),
            "local '" & name & "' has no reserved prefix"
  for line in text.splitLines:
    let bare = line.strip
    if bare.len > 1 and bare[^1] == ':' and bare[0] in Letters and ' ' notin bare:
      doAssert line == bare, "label not at column 0: " & bare
      doAssert bare.startsWith("nvl_"), "label " & bare & " has no reserved prefix"
  let stubs = text[text.find("#Else") .. ^1]
  doAssert "On Error" notin stubs and "nvl_stale" notin stubs and "nvs_Again" notin stubs,
    "a 32-bit stub retries"
  let listed = bodyOf(lines, "IsList")
  doAssert "On Error Resume Next" in listed and "Err.Clear" in listed and
    "On Error GoTo 0" in listed and "nvl_stale" notin listed,
    "IsList handler was left active across the new one"
  let other = renderBas("Other", [anExport("f", @[])])
  doAssert "Other.dll was replaced while Excel ran and VBA still holds the old copy." in
    other, "the 20001 text does not name the DLL"
  doAssert "Err.Raise 20001, \"Other\"" in other

block host_words_do_not_leak:
  ## Saw fail first: a planted `database` in the Word module was still accepted.
  for host in VbaHost:
    let text = renderBas("MyLib", [], spec(host))
    for other in VbaHost:
      if other != host:
        doAssert spec(other).fileNoun notin text,
          $host & " contains " & spec(other).fileNoun
        doAssert spec(other).program notin text,
          $host & " contains " & spec(other).program

block golden_module:
  checkGolden("MyLib.bas", renderBas("MyLib", goldenExports(), "mylib.nim"))

func hasWord(text, word: string): bool =
  ## True when `word` is a whole identifier in `text`, ignoring case.
  let low = text.toLowerAscii
  let w = word.toLowerAscii
  var start = 0
  while start < low.len:
    let at = low.find(w, start)
    if at < 0:
      return false
    let before =
      if at == 0:
        ' '
      else:
        low[at - 1]
    let after = at + w.len
    let nextc =
      if after >= low.len:
        ' '
      else:
        low[after]
    if before notin IdentChars and nextc notin IdentChars:
      return true
    start = at + 1

func excelOnlyName(text: string): string =
  ## An Excel-only VBA form or whole word in `text`, or "".
  for form in ["Application.Caller", ".Value2"]:
    if form.toLowerAscii in text.toLowerAscii:
      return form
  for word in [
    "Range", "ThisWorkbook", "Worksheet", "MyLib_Put", "Excel", "workbook",
    "RangeValues", "NeedsVariable", "IsList",
  ]:
    if hasWord(text, word):
      return word

block word_module:
  ## Saw fail first: a substring check of "range" failed on the doc comment
  ## "Arrange the Excelsior." with `Word module contains Range`.
  let text = renderBas("MyLib", goldenExports(), "mylib.nim", host = vhWord)
  doAssert excelOnlyName(text).len == 0, "Word module contains " & excelOnlyName(text)
  var noted = goldenExports()
  noted[0].doc = "Arrange the Excelsior."
  let notedText = renderBas("MyLib", noted, host = vhWord)
  doAssert "Arrange the Excelsior." in notedText
  doAssert excelOnlyName(notedText).len == 0,
    "Word module contains " & excelOnlyName(notedText)
  noted[0].doc = "Returns intervals as ranges."
  let ranges = renderBas("MyLib", noted, host = vhWord)
  doAssert "Returns intervals as ranges." in ranges
  doAssert excelOnlyName(ranges).len == 0,
    "Word module contains " & excelOnlyName(ranges)
  doAssert excelOnlyName(renderBas("MyLib", goldenExports())).len > 0
  doAssert "nvl_path = MacroContainer.Path" in text
  doAssert "save this document or template beside it" in text
  doAssert "nvl_path = OneDriveDll(nvl_path)" in text
  doAssert blockProblem(text).len == 0, blockProblem(text)
  checkGolden("Synthetic.Word.bas", text)

block worksheet_switch_is_on_the_host_spec:
  ## Saw fail first: helpers followed a separate `excel` flag, so a non-Excel spec with
  ## `worksheet` true had no caller check.
  let on = HostSpec(
    program: "Host",
    fileNoun: "file",
    folderExpr: "Container.Path",
    canHaveWebPath: false,
    worksheet: true,
  )
  let off = HostSpec(
    program: "Excel",
    fileNoun: "workbook",
    folderExpr: "ThisWorkbook.Path",
    canHaveWebPath: true,
    worksheet: false,
  )
  let withHelpers = renderBas("MyLib", goldenExports(), on)
  let without = renderBas("MyLib", goldenExports(), off)
  doAssert "Application.Caller" in withHelpers,
    "worksheet spec omitted the caller check"
  doAssert "Private Function RangeValues" in withHelpers,
    "worksheet spec omitted RangeValues"
  doAssert "ByVal anchor As Range" in withHelpers, "worksheet spec omitted _Put"
  doAssert "Public Sub MyLib_Put(ByRef anchor As Variant" in withHelpers,
    "worksheet spec omitted the 32-bit _Put stub"
  doAssert ", for Host" notin withHelpers, "worksheet spec used the non-Excel header"
  doAssert "Application.Caller" notin without,
    "worksheet false still emitted the caller check"
  doAssert "Private Function RangeValues" notin without,
    "worksheet false still emitted RangeValues"
  doAssert "MyLib_Put" notin without, "worksheet false still emitted _Put"
  doAssert ", for Excel" in without, "worksheet false omitted the host header"
  doAssert blockProblem(withHelpers).len == 0, blockProblem(withHelpers)
  doAssert blockProblem(without).len == 0, blockProblem(without)

block a_host_without_web_paths_skips_onedrive:
  ## Saw fail first: the http branch and `OneDriveDll` were emitted for every host, so
  ## this failed with `http branch in a host that has no web path`.
  let spec = HostSpec(
    program: "Host",
    fileNoun: "file",
    folderExpr: "Container.Path",
    canHaveWebPath: false,
  )
  let text = renderBas("MyLib", goldenExports(), spec)
  doAssert "Like \"http" notin text, "http branch in a host that has no web path"
  doAssert "UrlDecode" notin text, "UrlDecode in a host that has no web path"
  doAssert "OneDriveDll" notin text, "OneDrive lookup in a host that has no web path"
  doAssert "nvl_path = Container.Path" in text
  doAssert "nvl_path = nvl_path & \"\\MyLib.dll\"" in text
  doAssert blockProblem(text).len == 0, blockProblem(text)
  doAssert renderBas("MyLib", goldenExports(), spec(vhExcel)) ==
    renderBas("MyLib", goldenExports())

block custom_host_text_is_single_line_ascii:
  ## Saw fail first: program = "\u00C9diteur" was rendered, putting UTF-8 in the header.
  let base = HostSpec(program: "Host", fileNoun: "file", folderExpr: "Container.Path")
  proc refused(spec: HostSpec, field: string, example = "") =
    var raised = false
    try:
      discard renderBas("MyLib", [], spec)
    except ValueError as e:
      raised = true
      doAssert field in e.msg and "single-line ASCII" in e.msg, e.msg
    doAssert raised, field & " was rendered " & example

  var spec = base
  spec.program = "\u00C9diteur"
  refused(spec, "program")
  spec = base
  spec.fileNoun = "file\nname"
  refused(spec, "fileNoun")
  spec = base
  spec.folderExpr = "Container.Path\r"
  refused(spec, "folderExpr")
  # Saw fail first: the old predicate allowed empty, quoted and control-byte text.
  for bad in ["", "Host \"X\"", "a\0b", "a\tb", "a\x7fb"]:
    spec = base
    spec.program = bad
    refused(spec, "program", bad.escape)
    spec = base
    spec.fileNoun = bad
    refused(spec, "fileNoun", bad.escape)
  # folderExpr is a VBA expression: a double quote is allowed. Empty and control bytes are not.
  # Saw fail first: a quoted folderExpr was refused with `host folderExpr is not single-line ASCII`.
  for bad in ["", "a\0b", "a\tb", "a\x7fb"]:
    spec = base
    spec.folderExpr = bad
    refused(spec, "folderExpr", bad.escape)
  spec = base
  spec.folderExpr = "Environ$(\"APPDATA\") & \"\\Microsoft\\Outlook\""
  doAssert "nvl_path = Environ$(\"APPDATA\") & \"\\Microsoft\\Outlook\"" in
    renderBas("MyLib", [], spec)
  spec = base
  spec.locationAdvice = "a\"b"
  # Without its guard the double quote became part of the VBA string.
  refused(spec, "locationAdvice", spec.locationAdvice.escape)
  doAssert "nvl_path = Container.Path" in renderBas("MyLib", [], base)

block every_builtin_spec_renders:
  ## Saw fail first: `renderBas("MyLib", [], spec(vhOutlook))` raised
  ## `host folderExpr is not single-line ASCII`. The host overload skipped that check.
  for host in VbaHost:
    let throughSpec = renderBas("MyLib", [], spec(host))
    doAssert throughSpec == renderBas("MyLib", [], host = host), $host
    doAssert "nvl_path = " & spec(host).folderExpr in throughSpec, $host

block outlook_otm_is_not_moved_or_reopened:
  ## Saw fail first: TooLongText said `Move the VbaProject.otm and MyLib.dll to a shorter folder.`
  ## and the second 453 said `open the VbaProject.otm again.`
  ## Also saw fail first: TooLongText advised only a shorter module name, which is at most
  ## 31 characters, so it did not say the APPDATA folder itself is too long.
  ## Also saw fail first: TooLongText said `Use a shorter module name. A module name is
  ## at most 31 characters, so the APPDATA folder itself is too long`, treating a shorter
  ## name and a too-long APPDATA folder as certain.
  let text = renderBas("MyLib", [], spec(vhOutlook))
  doAssert "A shorter module name may help." in text,
    "too-long text does not say a shorter module name may help"
  doAssert "A redirected or roaming APPDATA folder may be too long by itself." in text,
    "too-long text does not say APPDATA may be too long by itself"
  doAssert "Use a shorter module name." notin text,
    "too-long text still always advises a shorter module name"
  doAssert "APPDATA folder itself is too long" notin text,
    "too-long text still says the APPDATA folder itself is too long"
  doAssert "Move the VbaProject.otm" notin text,
    "too-long text still moves VbaProject.otm"
  doAssert "Restart Outlook." in text, "second 453 does not advise restarting Outlook"
  doAssert "open the VbaProject.otm again" notin text,
    "second 453 still reopens VbaProject.otm"
  let excel = renderBas("MyLib", [])
  doAssert "Move the workbook and MyLib.dll to a shorter folder." in excel
  doAssert "Close Excel and open the workbook again." in excel

block fixed_file_selects_outlook_texts:
  ## Saw fail first: the texts were still chosen by `fileNoun == "VbaProject.otm"`.
  ## A spec with fileNoun "store" and fixedFile true said to move the store, and a
  ## spec with fileNoun "VbaProject.otm" and fixedFile false advised a shorter name.
  doAssert spec(vhOutlook).fixedFile, "Outlook spec does not mark a fixed file"
  for host in [vhExcel, vhWord, vhAccess, vhPowerPoint]:
    doAssert not spec(host).fixedFile, $host & " marks a fixed file"
  let fixed = HostSpec(
    program: "Host", fileNoun: "store", folderExpr: "Container.Path", fixedFile: true
  )
  let fixedText = renderBas("MyLib", [], fixed)
  doAssert "A shorter module name may help." in fixedText,
    "fixedFile did not select the too-long text"
  doAssert "A redirected or roaming APPDATA folder may be too long by itself." in
    fixedText, "fixedFile did not say APPDATA may be too long by itself"
  doAssert "Restart Host." in fixedText, "fixedFile did not select the restart text"
  doAssert "Move the store" notin fixedText, "fixedFile still moves the file"
  doAssert "open the store again" notin fixedText, "fixedFile still reopens the file"
  let nounOnly = HostSpec(
    program: "Outlook", fileNoun: "VbaProject.otm", folderExpr: "Container.Path"
  )
  let nounText = renderBas("MyLib", [], nounOnly)
  doAssert "Move the VbaProject.otm and MyLib.dll to a shorter folder." in nounText,
    "fileNoun alone selected the fixed-file too-long text"
  doAssert "open the VbaProject.otm again." in nounText,
    "fileNoun alone selected the fixed-file restart text"
  doAssert "A shorter module name may help." notin nounText,
    "fileNoun alone said a shorter module name may help"
  doAssert "may be too long by itself" notin nounText,
    "fileNoun alone named a too-long APPDATA folder"

block another_copy_is_the_bound_file:
  ## Saw fail first: comparing paths with SameFile, this fails with
  ## `handle comparison is missing`.
  let text = renderBas("MyLib", goldenExports())
  let bound = text.find("nvl_bound = GetModuleHandleW(StrPtr(nvl_bare))")
  let load = text.find("nvl_dll = LoadLibraryW(StrPtr(nvl_path))")
  let compare = text.find("If nvl_bound <> 0 And nvl_bound <> nvl_dll Then")
  doAssert bound >= 0 and load > bound,
    "the bare-name lookup is not before LoadLibraryW"
  doAssert compare > load, "handle comparison is missing"
  doAssert text.find("nvl_bound = GetModuleHandleW", bound + 1) < 0, "second lookup"
  doAssert "SameFile" notin text
  doAssert "GetLongPathNameW" notin text
  doAssert "Another MyLib.dll is already loaded from " in text
  doAssert "GetModuleFileNameW" in text

block a_refused_load_is_given_back_if_the_file_was_loaded:
  ## Saw fail first: with a bare `FreeLibrary nvl_dll` on the two refusals this fails with
  ## `excel: a refusal after LoadLibraryW does not give the load back under its condition`,
  ## as it does with either one alone. With the look-up of the path after the load it fails
  ## with `excel: the path is not looked up before LoadLibraryW`.
  for host in VbaHost:
    let body =
      bodyOf(renderBas("MyLib", goldenExports(), host = host).splitLines, "Bind")
    let held =
      body.mapIt(it.strip).find("nvl_held = GetModuleHandleW(StrPtr(nvl_path))")
    let load = indexOf(body, "nvl_dll = LoadLibraryW(StrPtr(nvl_path))")
    doAssert load >= 0, $host & ": Bind does not load the DLL"
    doAssert held >= 0 and held < load,
      $host & ": the path is not looked up before LoadLibraryW"
    doAssert body.join("\n").count("nvl_held = ") == 1,
      $host & ": the answer of the look-up is overwritten"
    var refusals: seq[string]
    for i in load + 1 ..< body.len:
      if "Err.Raise" in body[i] and "If nvl_dll = 0 Then" notin body[i]:
        doAssert body[i - 1].strip == "If nvl_held <> 0 Then FreeLibrary nvl_dll",
          $host &
            ": a refusal after LoadLibraryW does not give the load back under its condition"
        refusals.add body[i].strip.split(',')[0]
    doAssert refusals == @["Err.Raise 20001", "Err.Raise 20002"],
      $host & ": " & $refusals
    doAssert body.join("\n").count("FreeLibrary") == 2,
      $host & ": a load is given back where nothing refused it"

block bind_messages_are_the_failure_table:
  let text = renderBas("MyLib", goldenExports())
  for needle in [
    "\"MyLib.dll is a 64-bit library and needs 64-bit Excel for Windows.\"",
    "MyLib.dll was not found beside this workbook (\" & path & _",
    "\"). Copy it into that folder.\"",
    " is not a 64-bit Windows library (Windows error 193).\"",
    "\"Another MyLib.dll is already loaded from \" & nvl_folder",
    "\". Close Excel, or keep one copy.\"",
    "\"MyLib.bas does not match MyLib.dll (\" & names & \" changed or \"",
    "Import the MyLib.bas built with this DLL.",
    "Err.Raise 20002, \"MyLib\", StaleText(", "#If Win64 Then", "#Else",
  ]:
    doAssert needle in text, needle

block a_path_of_260_characters_is_an_error:
  ## Saw fail first: no length check before GetFileAttributesW, this fails with
  ## `beside-workbook length check is missing`.
  let text = renderBas("MyLib", goldenExports())
  let beside = text.find("If Len(nvl_path) >= 260 Then Err.Raise 20001,")
  let besideAttr = text.find("GetFileAttributesW(StrPtr(nvl_path))")
  let candidate = text.find("If Len(nvl_candidate) >= 260 Then Err.Raise 20001,")
  let candidateAttr = text.find("GetFileAttributesW(StrPtr(nvl_candidate))")
  doAssert beside >= 0 and beside < besideAttr,
    "beside-workbook length check is missing"
  doAssert candidate >= 0 and candidate < candidateAttr,
    "OneDrive length check is missing"
  doAssert "is too long (\" & Len(path)" in text
  doAssert "Move the workbook and MyLib.dll to a shorter folder." in text
  doAssert "the generated module uses" in
    exportNameProblem(anExport("TooLongText", @[]), "MyLib")

block islist_does_not_save_or_restore_err:
  ## Saw fail first: putting the save and restore back fails the golden compare.
  let text = renderBas("MyLib", goldenExports())
  let start = text.find("Private Function IsList(")
  let stop = text.find("End Function", start)
  let body = text[start ..< stop]
  doAssert "Err.Clear" in body
  doAssert "nvl_saved" notin body, "IsList still saves Err"
  doAssert "Err.Number =" notin body, "IsList still restores Err"

block the_limits_page_says_a_call_clears_err:
  ## Every wrapper handles errors of its own, which clears VBA's `Err`; the limits page says so
  ## below its table of error numbers. Changing the text to "A call leaves Err" failed.
  let limits = readFile(currentSourcePath().parentDir.parentDir / "docs" / "limits.md")
  let table = limits.find("\n| 20003 |")
  doAssert table >= 0, "no table of error numbers"
  let after = limits.find("\n\n", table) + 2
  doAssert limits.continuesWith(
    "A call of a library function clears `Err`, so read `Err` " & "before the next call.",
    after,
  ), limits[after ..< min(limits.len, after + 80)]

block a_multi_area_range_is_an_error:
  ## Saw fail first: reading Value2 with no Areas check fails the golden compare.
  let text = renderBas("MyLib", goldenExports())
  let check = text.find("If source.Areas.Count > 1 Then")
  let raised = text.find("Err.Raise 20003,", check)
  let value = text.find("RangeValues = source.Value2")
  doAssert check >= 0 and raised > check and raised < value,
    "multi-area check is missing"
  doAssert ": a Range with more than one area" in text
  doAssert "remove the module, then import again" in text
  let readme = readFile(
    currentSourcePath().parentDir.parentDir / "examples" / "mylib" / "README.md"
  )
  doAssert "remove the module, then import again" in readme

block powerpoint_miss_text_uses_an:
  ## Saw fail first: the miss text said `a active presentation`.
  let text = renderBas("MyLib", [], spec(vhPowerPoint))
  doAssert "could not be found for an active presentation opened from" in text
  doAssert "for a active presentation" notin text
  doAssert "could not be found for a workbook opened from" in renderBas("MyLib", [])
  doAssert "could not be found for a document or template opened from" in
    renderBas("MyLib", [], spec(vhWord))

block web_address_is_looked_up_in_the_onedrive_folders:
  let text = renderBas("MyLib", goldenExports())
  for needle in [
    "nvl_path = OneDriveDll(nvl_path)",
    "Array(\"OneDrive\", \"OneDriveCommercial\", \"OneDriveConsumer\")",
    "For nvl_tail = nvl_count To 0 Step -1",
    "nvl_folders(nvl_count) = UrlDecode(nvl_parts(nvl_i))",
    "could not be found for a workbook opened from", "was found in two OneDrive folders",
  ]:
    doAssert needle in text, needle

block put_and_unload_stay_the_vba_comparing_goes:
  ## Saw fail first: no `<module>_selfcheck` in `vbanames.problem` fails on
  ## `MyLib_SelfCheck is refused`.
  ## Declaring and assigning `nvl_file` again fails with `nvl_file`; reserving `chr` again
  ## fails on `Chr`.
  let text = renderBas("MyLib", goldenExports())
  for needle in [
    "Public Sub MyLib_Put(ByVal anchor As Range, ByRef value As Variant)",
    "    anchor.Resize(nvl_rows, nvl_columns).Value2 = value\r\nEnd Sub",
    "Public Sub MyLib_Unload()", "If FreeLibrary(nvl_dll) = 0 Then Exit For",
    "    ready = False\r\n    For nvl_i = 1 To 1000",
  ]:
    doAssert needle in text, needle
  for gone in [
    "SameTable", "EchoProblem", "nimvba_about", "nimvba_echo", "nvs_about", "nvs_echo",
    "MsgBox", "nvl_file",
  ]:
    doAssert gone notin text, gone
  for name in ["EchoProblem", "SameTable", "MsgBox", "Join", "Chr"]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib") == "", name
  doAssert "the module generates" in
    exportNameProblem(anExport("mylib_selfcheck", @[]), "MyLib"),
    "MyLib_SelfCheck is refused"

block self_check_renders_the_one_list:
  ## Saw fail first: with the first value written as a literal in `selfCheckLines`, this
  ## fails on `the changed value is not rendered`.
  const function = [
    "' Passes fixed values to the DLL: ok and a version, or the first value that differs.",
    "Public Function MyLib_SelfCheck() As String",
    "    Dim nvl_table(1 To 2, 1 To 2) As Variant",
    "    Dim nvl_nested As Variant, nvl_probe As Variant, nvl_r As Variant",
    "    Dim nvl_c As Long, nvl_n As Long", "    If Not ready Then Bind",
    "    nvl_table(1, 1) = 1.5", "    nvl_table(1, 2) = \"a\"",
    "    nvl_table(2, 1) = False", "    nvl_table(2, 2) = CLng(7)",
    "    nvl_nested = nvl_table",
    "    nvl_probe = Array(CLng(123456), CLngLng(5000000000#), 2.5, True, _",
    "        \"J\" & ChrW(246) & \"rg \"\"quoted\"\"\", \"\", Empty, CVErr(2042), nvl_nested)",
    "    On Error GoTo nvl_stale", "    nvl_c = nvs_selfcheck(nvl_probe, nvl_r)",
    "    On Error GoTo 0", "    If nvl_c <> 0 Then Fail \"MyLib_SelfCheck\", nvl_r",
    "    MyLib_SelfCheck = nvl_r", "    Exit Function", "nvl_stale:",
    "    nvs_Again nvl_n, \"MyLib_SelfCheck\"", "    Resume", "End Function",
  ]
  let text = renderBas("MyLib", goldenExports())
  doAssert function.join("\r\n") in text
  doAssert "Alias \"nimvba_selfcheck\"" in text
  var changed = SelfCheckProbe
  changed.values[0].value = numberCell(654321)
  changed.table[1][1].value = numberCell(8)
  let other = selfCheckLines("MyLib", changed).join("\r\n")
  doAssert "Array(CLng(654321), " in other and "nvl_table(2, 2) = CLng(8)" in other,
    "the changed value is not rendered"
  doAssert "123456" notin other

block golden_manifest:
  checkGolden("MyLib.json", renderManifest("MyLib", goldenExports()))

block manifest_is_valid_ascii_json_for_any_doc:
  let doc = "quote \" back \\ tab\t nul\0 bell\7 J\u00F6rg \u{1F600} end"
  let text = renderManifest("MyLib", [anExport("f", @[], doc = doc & "\xff!")])
  for c in text:
    doAssert c in {'\r', '\n', ' ' .. '~'}, $c.ord
  let node = parseJson(text)
  doAssert node["exports"][0]["doc"].getStr == doc & "\u{FFFD}!"

block nimvba_version_is_the_package_version:
  let nimble = readFile(currentSourcePath().parentDir.parentDir / "nimvba.nimble")
  doAssert ("version       = \"" & NimvbaVersion & "\"") in nimble.splitLines

block every_export_has_declare_wrapper_and_bind_line:
  let text = renderBas("MyLib", goldenExports())
  for e in goldenExports():
    doAssert ("Lib \"MyLib.dll\" Alias \"" & e.symbol & "\"") in text, e.name
    doAssert ("Public " & (if e.form == efSub: "Sub " else: "Function ") & e.name & "(") in
      text, e.name
    doAssert ("GetProcAddress(nvl_dll, \"" & e.symbol & "\")") in text, e.name

func firstStatement(text, name: string): string =
  ## The line after the header of the public procedure `name`, whose header is one line.
  let lines = text.splitLines
  for i, line in lines:
    if line.startsWith("Public Function " & name & "(") or
        line.startsWith("Public Sub " & name & "("):
      return lines[i + 1].strip
  doAssert false, "no public " & name

block a_function_no_cell_may_use_refuses_one_first:
  ## Saw fail first: before the refusal, `plain` began with its `Dim`. Dropping `not e.cell`
  ## from `refusalLines` gives `formula` the refusal; adding it after the `Dim` fails `plain`.
  let text = renderBas(
    "MyLib",
    [
      anExport("plain", @[param("values", etFloat64, vsTable)]),
      anExport("formula", @[param("values", etFloat64, vsTable)], cell = true),
      anExport("mapped", @[param("c", etFloat64, vsCell)], form = efMap, shape = vsCell),
      anExport("acts", @[param("values", etFloat64, vsTable)], form = efSub),
    ],
  )
  const refusal = "If TypeName(Application.Caller) = \"Range\" Then"
  doAssert firstStatement(text, "plain") == refusal, firstStatement(text, "plain")
  doAssert "Err.Raise 20003, \"MyLib\", " &
    "\"plain cannot be used in a cell: it is not marked vbaFormula\"" in text
  for name in ["formula", "mapped"]:
    doAssert firstStatement(text, name) != refusal, name
  doAssert text.count(refusal) == 1, $text.count(refusal)

block a_sub_has_no_refusal:
  ## Saw fail first: with `refusalLines` testing `not e.cell` alone, the Sub begins with the
  ## refusal. The Sub is the same text whether or not `cell` is set.
  let acts = @[param("values", etFloat64, vsTable, writeBack = true)]
  let plain = renderBas("MyLib", [anExport("acts", acts, form = efSub)])
  doAssert "Application.Caller" notin plain
  doAssert plain ==
    renderBas("MyLib", [anExport("acts", acts, form = efSub, cell = true)])

block continuation_limit:
  var params: seq[ExportParam]
  for i in 1 .. 900:
    params.add param("parameterNumber" & $i, etFloat64)
  doAssertRaises ValueError:
    discard renderBas("MyLib", [anExport("many", params)])

# ---------------------------------------------------------------------------
# Names VBA cannot hold
# ---------------------------------------------------------------------------

block macrocontainer_is_refused:
  ## Saw fail first: without `macrocontainer` in `vbanames.ModuleNames`,
  ## `exportNameProblem` accepted `MacroContainer`.
  const why =
    "'MacroContainer' is the name of a procedure or value the " &
    "generated module uses; rename the proc"
  doAssert exportNameProblem(anExport("MacroContainer", @[]), "MyLib") == why,
    "MacroContainer was accepted"
  doAssert exportNameProblem(anExport("MACROCONTAINER", @[]), "MyLib") ==
    why.replace("MacroContainer", "MACROCONTAINER")

block cell_references_keywords_and_module_names:
  for name in [
    "a1",
    "A1",
    "XFD1048576",
    "r1c1",
    "RC2",
    "R2C",
    "Double",
    "select",
    "Bind",
    "ready",
    "MyLib",
    "mylib_put",
    "MyLib_Unload",
    "nv_x",
    "nvl_x",
    "Environ",
    "caf\u00e9",
    "x" & repeat('y', 260),
  ]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib").len > 0, name
  for name in [
    "a", "XFE1", "A0", "A1048577", "AAAA1", "X1Y", "XFD1048577", "rc", "total1x",
    "name", "text", "c", "r", "rb", "cr", "rcx", "r_",
  ]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib") == "", name
    doAssert exportNameProblem(anExport("f", @[param(name, etInt32)]), "MyLib") == "",
      name
  doAssert exportNameProblem(anExport("ABC1", @[]), "MyLib").len > 0
  for module in ["", "1lib", "my-lib", "my.lib", "Double", "VB_Kit", repeat('m', 32)]:
    doAssert moduleNameProblem(module).len > 0, module
  doAssert moduleNameProblem("m" & repeat('y', 30)) == ""

block folder_objects_cannot_name_the_module:
  ## Saw fail first: removing a folder name from FolderObjects allowed that module name.
  const why = "is a host's folder object and cannot name the module"
  for module in [
    "MacroContainer", "ThisWorkbook", "MACROCONTAINER", "thisworkbook", "CodeProject",
    "codePROJECT", "ActivePresentation", "activePRESENTATION", "Environ", "ENVIRON",
  ]:
    let problem = moduleNameProblem(module)
    doAssert why in problem, module & " was accepted: " & problem
    doAssert "the DLL name '" & module & "' (from -o)" in problem, problem
    doAssert "the generated module uses" in
      exportNameProblem(anExport(module, @[]), "MyLib"),
      module & " was accepted as an export"
  doAssert moduleNameProblem("MyLib") == ""

block parameter_names:
  proc problemOf(params: seq[ExportParam]): string =
    exportNameProblem(anExport("f", params), "MyLib")

  doAssert "'b1' is a cell reference" in problemOf(@[param("b1", etInt32)])
  doAssert "'Sub' is a VBA keyword" in problemOf(@[param("Sub", etInt32)])
  for name in ["spc", "tab", "abs", "fix", "int", "sgn", "len"]:
    doAssert "'$#' is a VBA keyword" % name in problemOf(@[param(name, etInt32)]), name
    doAssert "'$#' is a VBA keyword" % name in
      exportNameProblem(anExport(name, @[]), "MyLib"), name
  doAssert "same name as the proc" in problemOf(@[param("F", etInt32)])
  doAssert "same name as parameter 'ab'" in
    problemOf(@[param("ab", etInt32), param("aB", etInt32)])
  doAssert "the generated module uses" in problemOf(@[param("strPtr", etInt32)])
  doAssert problemOf(@[param("left", etInt32)]) == ""
  for name in ["GetLongPathNameW", "SameFile"]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib") == "", name
  doAssert "the generated module uses" in
    exportNameProblem(anExport("GetModuleFileNameW", @[]), "MyLib")
  doAssert "no default but follows 'x'" in
    problemOf(@[param("x", etInt32, default = "1"), param("y", etInt32)])
  doAssert problemOf(@[param("left", etInt32), param("y", etInt32, default = "1")]) == ""

proc nimCheck(dir, name, source, flags: string, command = "check"): (string, int) =
  let path = dir / name & ".nim"
  writeFile(path, "import nimvba/exports\n" & source)
  let root = currentSourcePath().parentDir.parentDir
  execCmdEx(
    quoteShell(getCurrentCompilerExe()) & " " & command & " --hints:off --warnings:off " &
      flags & " --path:" & quoteShell(root / "src") & " --path:" &
      quoteShell(root / "deps" / "winim") & " --nimcache:" &
      quoteShell(dir / name & "-cache") & " " & quoteShell(path)
  )

func moduleGlobals(text: string): HashSet[string] =
  ## Unqualified names that the rendered code takes from VBA or the host.
  var locals = toHashSet(namesFromDeclare(text))
  for line in logicalLines(text):
    let words = tokens(line)
    if words.len > 0:
      locals.incl declaredNames(words).toHashSet
      if words.len > 2 and words[0].text in ["Private", "Public"] and
          words[1].text in ["Sub", "Function"]:
        locals.incl bare(words[2].text)
  for line in logicalLines(text):
    let words = tokens(line)
    if words.len > 0 and words[0].text notin ["'", "#", "Attribute", "Option"] and
        not (words.len > 1 and words[1].text == "Declare"):
      for i, token in words:
        if token.kind == tkWord:
          let name = bare(token.text)
          let syntax =
            (name == "error" and i > 0 and words[i - 1].text == "On") or
            (name == "step" and words[0].text == "For")
          if not isVbaKeyword(name) and name notin locals and not syntax and
              (i == 0 or words[i - 1].text != ".") and
              not (i > 0 and words[i - 1].text == "&" and not token.spaced):
            result.incl name

block dll_names_match_the_generated_modules:
  ## Saw fail first: without the generated-name check, Excel accepted `Application`.
  let listed = toHashSet(
    @WrapperGlobals & @ModuleGlobals & @WorksheetWrapperGlobals & @WorksheetModuleGlobals &
      @FolderPathGlobals & @WebPathGlobals
  )
  for host in VbaHost:
    for exports in [goldenExports(), @[anExport("action", @[], form = efSub)]]:
      let used = moduleGlobals(renderBas("Kit", exports, host = host))
      for name in (used + listed).toSeq.sorted:
        let problem = moduleNameProblem(name.toUpperAscii, host, exports)
        let refused = name in used or name in FolderObjects
        doAssert (problem.len > 0) == refused, $host & "/" & name & ": " & problem

block dll_name_shadows_vba:
  ## Saw fail first: `-o:InStr.dll` built in every host despite its call to InStr.
  let dir = getTempDir() / "nimvba-tcodegen-dll-names-" & $getCurrentProcessId()
  createDir(dir)
  defer:
    removeDir(dir)
  for host in VbaHost:
    let (output, code) = nimCheck(
      dir,
      $host,
      "proc fine(): int32 {.vbaExport.} = 1\n",
      "--app:lib -d:nimvbaHost=" & $host & " -o:" & quoteShell(dir / "InStr.dll"),
      command = "c --compileOnly",
    )
    doAssert code != 0, $host & " compiled InStr.dll"
    doAssert "the DLL name 'InStr' (from -o) is the name of a procedure or value the " &
      "generated module uses" in output, output

block refusals_at_the_proc_line:
  let dir = getTempDir() / "nimvba-tcodegen-" & $getCurrentProcessId()
  createDir(dir)
  const ok = "proc fine(a: int32) {.vbaExport.} = discard\n"
  for (name, source, flags, needle, line) in [
    (
      "unknownHost", ok, "--app:lib -d:nimvbaHost=bogus",
      "nimvbaHost=bogus, expected excel, word, access, powerpoint, outlook or other", 2,
    ),
    (
      "useCollision", "proc kit_USE() {.vbaExport.} = discard\n",
      "--app:lib -d:nimvbaHost=other -o:Kit.dll",
      "'kit_USE' is the name of a procedure", 2,
    ),
    (
      "keyword",
      ok & "proc `end`(a: int32) {.vbaExport.} = discard\n",
      "--app:lib -o:Kit.dll",
      "'end' is a VBA keyword",
      3,
    ),
    (
      "cell",
      ok & "proc total(b2: int32) {.vbaExport.} = discard\n",
      "--app:lib -o:Kit.dll",
      "parameter 'b2' is a cell reference",
      3,
    ),
    # A check without -o has no DLL name, and still applies the rules that need none.
    (
      "keywordNoOut",
      ok & "proc `end`(a: int32) {.vbaExport.} = discard\n",
      "--app:lib",
      "'end' is a VBA keyword",
      3,
    ),
    (
      "cellNoOut",
      ok & "proc total(b2: int32) {.vbaExport.} = discard\n",
      "--app:lib",
      "parameter 'b2' is a cell reference",
      3,
    ),
    (
      "usedProc",
      ok & "proc Mid(a: int32) {.vbaExport.} = discard\n",
      "--app:lib -o:Kit.dll",
      "'Mid' is the name of a procedure or value the generated module uses",
      3,
    ),
    (
      "macroContainer",
      ok & "proc MacroContainer(a: int32) {.vbaExport.} = discard\n",
      "--app:lib -o:Kit.dll",
      "'MacroContainer' is the name of a procedure or value the generated module uses",
      3,
    ),
    (
      "usedParam",
      ok & "proc total(Mid: int32) {.vbaExport.} = discard\n",
      "--app:lib -o:Kit.dll",
      "parameter 'Mid' is the name of a procedure or value the generated module uses",
      3,
    ),
    (
      "helper", "proc Kit_Put() {.vbaExport.} = discard\n", "--app:lib -o:Kit.dll",
      "'Kit_Put' is the name of a procedure the module generates", 2,
    ),
    (
      "module",
      ok & ok.replace("fine", "other"),
      "--app:lib -o:my-lib.dll",
      "the DLL name 'my-lib' (from -o) is not a VBA module name",
      2,
    ),
    (
      "folderMacro", ok, "--app:lib -o:MacroContainer.dll",
      "the DLL name 'MacroContainer' (from -o) is a host's folder object", 2,
    ),
    (
      "folderBook", ok, "--app:lib -o:ThisWorkbook.dll",
      "the DLL name 'ThisWorkbook' (from -o) is a host's folder object", 2,
    ),
  ]:
    let (output, code) = nimCheck(dir, name, source, flags)
    doAssert code != 0, name & " compiled:\n" & output
    doAssert needle in output, name & ":\n" & output
    doAssert name & ".nim(" & $line & ", " in output, name & ":\n" & output
  # Saw fail first: without each folder lookup name in FolderObjects, the DLL name passed.
  for (host, module) in [
    ("access", "CodeProject"),
    ("powerpoint", "ActivePresentation"),
    ("outlook", "Environ"),
  ]:
    let name = host & "Folder"
    let flags = "--app:lib -d:nimvbaHost=" & host & " -o:" & module & ".dll"
    let (output, code) = nimCheck(dir, name, ok, flags)
    doAssert code != 0 and "is a host's folder object" in output and
      name & ".nim(2, " in output,
      module & " was accepted or failed elsewhere:\n" & output
  # Outside a library no module is written, so no name is refused.
  let (output, code) =
    nimCheck(dir, "exe", "proc total(b2: int32) {.vbaExport.} = discard\n", "")
  doAssert code == 0, output
  removeDir(dir)

block base_names_a_proc_and_a_parameter:
  # `base` is a keyword only in `Option Base`. Saw fail first: with `base` in
  # `vbanames.Keywords`, both fixtures were refused as a VBA keyword.
  let dir = getTempDir() / "nimvba-tcodegen-base-" & $getCurrentProcessId()
  createDir(dir)
  for (name, source, declaration) in [
    (
      "baseProc", "proc base(a: int32) {.vbaExport.} = discard\n",
      "Public Sub base(ByVal a As Long)",
    ),
    (
      "baseParam", "proc total(base: int32) {.vbaExport.} = discard\n",
      "Public Sub total(ByVal base As Long)",
    ),
  ]:
    # A compile, not a check, which writes no module.
    let (output, code) = nimCheck(
      dir,
      name,
      source,
      "--app:lib -o:" & quoteShell(dir / "Kit.dll"),
      command = "c --compileOnly",
    )
    doAssert code == 0, name & " refused:\n" & output
    let bas = readFile(dir / "Kit.bas")
    doAssert declaration in bas, name & ":\n" & bas
  removeDir(dir)

block keyword_list_is_the_proven_words:
  # What Excel for Microsoft 365 (64-bit) rejected as a variable, parameter and procedure
  # name in December 2026, less `vb_name`: a change to the list or to this copy fails.
  # Saw fail first: without `lineinput` in `vbanames.Keywords` on the count, and without the
  # `vb_` rule of `isVbaKeyword` on `VB_Name`.
  const proven = [
    "abs", "addressof", "and", "any", "array", "as", "attribute", "boolean", "byref",
    "byte", "byval", "call", "case", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cdec",
    "cdecl", "cint", "circle", "clng", "clnglng", "clngptr", "close", "const", "csng",
    "cstr", "currency", "cvar", "cverr", "date", "debug", "decimal", "declare",
    "defbool", "defbyte", "defcur", "defdate", "defdbl", "defdec", "defint", "deflng",
    "deflnglng", "deflngptr", "defobj", "defsng", "defstr", "defvar", "dim", "do",
    "doevents", "double", "each", "else", "elseif", "empty", "end", "endif", "enum",
    "eqv", "erase", "event", "exit", "false", "fix", "for", "friend", "function", "get",
    "global", "gosub", "goto", "if", "imp", "implements", "in", "input", "inputb",
    "int", "integer", "is", "lbound", "len", "lenb", "let", "like", "lineinput",
    "local", "lock", "long", "longlong", "longptr", "loop", "lset", "me", "mod", "new",
    "next", "not", "nothing", "null", "on", "open", "option", "optional", "or",
    "paramarray", "preserve", "print", "private", "pset", "public", "put", "raiseevent",
    "redim", "rem", "resume", "return", "rset", "scale", "seek", "select", "set", "sgn",
    "shared", "single", "spc", "static", "stop", "string", "sub", "tab", "then", "to",
    "true", "type", "typeof", "ubound", "unlock", "until", "variant", "wend", "while",
    "with", "withevents", "write", "xor",
  ]
  doAssert Keywords.len == 149, $Keywords.len
  doAssert @Keywords == @proven
  for name in proven:
    doAssert isVbaKeyword(name) and isVbaKeyword(name.toUpperAscii), name
  for name in ["VB_Name", "vb_name", "Vb_Description", "vb_", "vb_anything"]:
    doAssert isVbaKeyword(name), name
  for name in ["vb", "vbName", "avb_name"]:
    doAssert not isVbaKeyword(name), name

block accepted_words_name_a_proc_and_a_parameter:
  # The words Excel takes as identifiers, `mid` apart, each as a proc name and as a
  # parameter name. Saw fail first: with `append` in `vbanames.Keywords`, the compile was
  # refused with `'append' is a VBA keyword`; with `alias` in `vbanames.WrapperNames`, with
  # `'alias' is the name of a procedure or value the generated module uses`.
  const accepted = [
    "alias", "append", "atn", "base", "binary", "cos", "error", "exp", "lib", "line",
    "log", "midb", "object", "property", "ptrsafe", "rnd", "sin", "sqr", "step", "tan",
  ]
  var source = ""
  for name in accepted:
    source.add "proc `" & name & "`(a: int32) {.vbaExport.} = discard\n"
    source.add "proc takes_" & name & "(`" & name & "`: int32) {.vbaExport.} = discard\n"
  let dir = getTempDir() / "nimvba-tcodegen-accepted-" & $getCurrentProcessId()
  createDir(dir)
  # A compile, not a check, which writes no module.
  let (output, code) = nimCheck(
    dir,
    "accepted",
    source,
    "--app:lib -o:" & quoteShell(dir / "Kit.dll"),
    command = "c --compileOnly",
  )
  doAssert code == 0, output
  let bas = readFile(dir / "Kit.bas")
  for name in accepted:
    doAssert "Public Sub " & name & "(ByVal a As Long)" in bas, name
    doAssert "Public Sub takes_" & name & "(ByVal " & name & " As Long)" in bas, name
  removeDir(dir)

block of_the_freed_words_only_mid_is_refused:
  # Of the 21 words Excel takes as identifiers, only `mid` is refused: Excel stops on a
  # function or parameter named mid in a module that calls Mid$.
  # Saw fail first: with `alias`, `error`, `lib`, `ptrsafe` and `step` also in
  # `vbanames.WrapperNames`, `alias` was refused; with `mid` taken out, `mid` was accepted.
  const freed = [
    "alias", "append", "atn", "base", "binary", "cos", "error", "exp", "lib", "line",
    "log", "mid", "midb", "object", "property", "ptrsafe", "rnd", "sin", "sqr", "step",
    "tan",
  ]
  const why = "' is the name of a procedure or value the generated module uses; rename "
  for word in freed:
    for name in [word, word.toUpperAscii]:
      let asExport = exportNameProblem(anExport(name, @[]), "MyLib")
      let asParam = exportNameProblem(anExport("f", @[param(name, etInt32)]), "MyLib")
      if word == "mid":
        doAssert asExport == "'" & name & why & "the proc", asExport
        doAssert asParam == "parameter '" & name & why & "it", asParam
      else:
        doAssert asExport == "", asExport
        doAssert asParam == "", asParam

block module_is_ascii_with_crlf_and_short_lines:
  let long = "J\u00F6rg \u{1F600} " & repeat("word ", 400) & repeat('z', 2000)
  var params: seq[ExportParam]
  for i in 1 .. 600:
    params.add param("parameterNumber" & $i, etFloat64)
  let text = renderBas(
    "MyLib",
    [
      anExport("f", @[], doc = long),
      anExport("g", @[], doc = "a _"),
      anExport("many", params),
    ],
    "caf\u00E9.nim",
  )
  for c in text:
    doAssert c in {'\r', '\n', ' ' .. '~'}, $c.ord
  doAssert text.count('\n') == text.count("\r\n")
  doAssert "' J?rg ? word" in text
  doAssert " from caf?.nim for" in text
  doAssert "' a _.\r\n" in text
  var continued = 0
  for line in text.split("\r\n"):
    doAssert line.len <= 1023, $line.len
    continued =
      if line.endsWith(" _"):
        continued + 1
      else:
        0
    doAssert continued <= 24, line

# ---------------------------------------------------------------------------
# The files beside the output
# ---------------------------------------------------------------------------

block build_warnings_at_the_first_export:
  ## Saw fail first: without the warnings, the wrong builds have no diagnostic.
  ## Without the command aliases, the `compile` row had no warning.
  ## With the warning ending `--os:windows --cpu:amd64.`, the expected config.nims
  ## sentence did not match.
  let dir = getTempDir() / "nimvba-tcodegen-warnings-" & $getCurrentProcessId()
  createDir(dir)
  defer:
    removeDir(dir)
  const
    map = "proc mapValue(x: float64): float64 {.vbaMap.} = x\n"
    formula = "proc formulaValue(x: float64): float64 {.vbaFormula.} = x\n"
    exported = "proc vbaValue(x: float64): float64 {.vbaExport.} = x\n"
    exports = map & formula & exported
    targetWarning =
      "This library targets " & hostOS &
      ". VBA loads a Windows DLL. See docs/guide/getting-started.md, \"Build the DLL\", for " &
      "the config.nims that builds one."
    appWarning =
      "The output name ends in .dll. Add --app:lib to build a library for VBA."
    native = when defined(windows): "" else: targetWarning
  for (name, command, flags, ext, source, expected, line) in [
    ("namedLib", "c", "--app:lib", ".dll", exports, native, 2),
    ("defaultLib", "c", "--app:lib", "", exported & map & formula, native, 2),
    ("noLib", "c", "", ".DLL", formula & exported & map, appWarning, 2),
    ("cppExe", "cpp", "", ".dll", exports, appWarning, 2),
    ("compileExe", "compile", "", ".dll", exports, appWarning, 2),
    ("ccExe", "CC", "", ".dll", exports, appWarning, 2),
    ("compileCExe", "compileToC", "", ".dll", exports, appWarning, 2),
    ("compileCppExe", "compileToCpp", "", ".dll", exports, appWarning, 2),
    ("plain", "c", "", "", exports, "", 2),
    ("windowsLib", "c", "--os:windows --cpu:amd64 --app:lib", ".dll", exports, "", 2),
    ("windowsExe", "c", "--os:windows --cpu:amd64", ".dll", exports, appWarning, 2),
    ("checkLib", "check", "--app:lib", ".dll", exports, "", 2),
    ("checkExe", "check", "", ".dll", exports, "", 2),
    ("runExe", "r", "", ".dll", exports, "", 2),
    ("noExport", "c", "", ".dll", "discard\n", "", 2),
    ("quiet", "c", "--warnings:off", ".dll", exports, "", 2),
    (
      "pushOff",
      "c",
      "",
      ".dll",
      "{.push warning[User]: off.}\n" & exports & "{.pop.}\n",
      "",
      3,
    ),
  ]:
    let compileOnly = if command in ["check", "r"]: "" else: " --compileOnly"
    let outFile =
      if ext.len > 0:
        " -o:" & quoteShell(dir / (name & ext))
      else:
        ""
    let (output, code) = nimCheck(
      dir,
      name,
      source,
      "--warnings:on --outdir:" & quoteShell(dir) & compileOnly & outFile & " " & flags,
      command,
    )
    doAssert code == 0, name & ": " & output
    let warnings = output.splitLines.filterIt(
      ") Warning: This library targets " in it or
        ") Warning: The output name ends in .dll." in it
    )
    if expected.len == 0:
      doAssert warnings.len == 0, name & ": unexpected warning:\n" & output
    else:
      doAssert warnings.len == 1, name & ": expected one warning:\n" & output
      doAssert name & ".nim(" & $line & ", " in warnings[0] and
        warnings[0].endsWith(") Warning: " & expected & " [User]"), output

block build_writes_both_files_beside_the_output:
  let root = currentSourcePath().parentDir.parentDir
  let nim = quoteShell(getCurrentCompilerExe())
  var cross = ""
  when not defined(windows):
    if findExe("zig").len > 0:
      # This tree only: a parent config.nims names the outer tree's tools/zigcc.
      let (flags, code) =
        execCmdEx(nim & " --skipParentCfg:on --hints:off winFlags", workingDir = root)
      doAssert code == 0, flags
      doAssert root / "tools" / "zigcc" in flags, flags
      for flag in flags.splitLines:
        if flag.len > 0:
          cross.add " " & quoteShell(flag)
    else:
      echo "SKIP cross-build of the fixture library: zig is not on PATH"
  when defined(windows):
    const run = true
  else:
    let run = cross.len > 0
  if run:
    let dir = getTempDir() / "nimvba-tcodegen-build-" & $getCurrentProcessId()
    createDir(dir)
    let source = dir / "mylib.nim"
    const two = """
import nimvba/exports

proc addInts(a, b: int32): int32 {.vbaExport.} =
  ## Adds two whole numbers.
  a + b

proc greet(name: string): string {.vbaExport.} =
  "hello, " & name
"""
    proc build(output: string, flags = "--app:lib") =
      let (log, code) = execCmdEx(
        nim & " c --hints:off --warnings:off " & flags & cross & " --path:" &
          quoteShell(root / "src") & " --path:" & quoteShell(root / "deps" / "winim") &
          " --nimcache:" & quoteShell(dir / "cache") & " -o:" & quoteShell(output) & " " &
          quoteShell(source)
      )
      doAssert code == 0, log

    writeFile(source, two)
    let out1 = dir / "not yet here" / "deeper"
    build(out1 / "MyLib.dll")
    let bas = readFile(out1 / "MyLib.bas")
    doAssert "' Generated by nimvba " & NimvbaVersion & " from mylib.nim for MyLib.dll" in
      bas
    doAssert "Public Function addInts(" in bas and "Public Function greet(" in bas
    let manifest = parseJson(readFile(out1 / "MyLib.json"))
    doAssert manifest["exports"].len == 2
    doAssert manifest["exports"][0]["doc"].getStr == "Adds two whole numbers."

    # Rewritten whole: an export that is gone leaves both files.
    writeFile(source, two.split("proc greet")[0])
    build(out1 / "MyLib.dll")
    doAssert "greet" notin readFile(out1 / "MyLib.bas")
    doAssert parseJson(readFile(out1 / "MyLib.json"))["exports"].len == 1

    # An executable gets no files.
    writeFile(source, two)
    build(dir / "exe" / "MyApp.exe", flags = "--app:console")
    doAssert not fileExists(dir / "exe" / "MyApp.bas")
    doAssert not fileExists(dir / "exe" / "MyApp.json")
    removeDir(dir)

block a_line_vba_cannot_hold_raises:
  doAssertRaises ValueError:
    discard renderBas("MyLib", [], source = repeat('a', 1100))

block refusals_of_what_cannot_be_written:
  let dir = getTempDir() / "nimvba-tcodegen-write-" & $getCurrentProcessId()
  createDir(dir)
  var params: seq[string]
  for i in 1 .. 900:
    params.add "parameterNumber" & $i & ": float64"
  let (long, longCode) = nimCheck(
    dir,
    "long",
    "proc many(" & params.join("; ") & ") {.vbaExport.} = discard\n",
    "--app:lib -o:Kit.dll",
  )
  doAssert longCode != 0 and "{.vbaExport.} the VBA line starting" in long, long
  doAssert "long.nim(2, " in long, long
  writeFile(dir / "file", "")
  let (blocked, blockedCode) = nimCheck(
    dir,
    "blocked",
    "proc f() {.vbaExport.} = discard\n",
    "--app:lib -o:" & quoteShell(dir / "file" / "out" / "Kit.dll"),
    "c --compileOnly",
  )
  doAssert blockedCode != 0 and "could not create the output folder" in blocked, blocked
  createDir(dir / "Kit.bas")
  let (occupied, occupiedCode) = nimCheck(
    dir,
    "occupied",
    "proc f() {.vbaExport.} = discard\n",
    "--app:lib -o:" & quoteShell(dir / "Kit.dll"),
    "c --compileOnly",
  )
  doAssert occupiedCode != 0 and "could not write" in occupied, occupied
  doAssert "Kit.bas" in occupied, occupied
  doAssert "occupied.nim(2, " in occupied, occupied
  doAssert "unhandled exception" notin occupied and "[IOError]" notin occupied, occupied
  # A link to a missing file in an existing directory is created through by `: >`.
  # A link whose target parent does not exist fails. Each shell words the reason its own way.
  when not defined(windows):
    let link = dir / "link.bas"
    createSymlink(dir / "missing" / "Kit.bas", link)
    let (dangling, danglingCode) = nimCheck(
      dir,
      "dangling",
      "proc f() {.vbaExport.} = discard\n",
      "--app:lib -o:" & quoteShell(dir / "link.dll"),
      "c --compileOnly",
    )
    doAssert danglingCode != 0 and "could not write" in dangling, dangling
    doAssert "link.bas" in dangling, dangling
    doAssert "dangling.nim(2, " in dangling, dangling
    doAssert "unhandled exception" notin dangling and "[IOError]" notin dangling,
      dangling
  removeDir(dir)

block vba_signature_is_the_joined_bas_line:
  let bas = renderBas("MyLib", goldenExports())
  let manifest = parseJson(renderManifest("MyLib", goldenExports()))
  for e in manifest["exports"]:
    let want = e["vbaSignature"].getStr
    var found = false
    for line in logicalLines(bas):
      if line == want:
        found = true
    doAssert found, e["name"].getStr & ": " & want

block the_example_builds_a_module_and_a_manifest:
  # The six procs of the example, built as a library: the module passes the block, `#Else`
  # and name checks above, and each manifest entry is the proc's form, types, write-back
  # and default, with the symbol of that signature.
  let root = currentSourcePath().parentDir.parentDir
  let dir = getTempDir() / "nimvba-tcodegen-design-" & $getCurrentProcessId()
  createDir(dir)
  proc build(flags: string) =
    let (log, code) = execCmdEx(
      quoteShell(getCurrentCompilerExe()) & " c " & flags &
        " --compileOnly --app:lib --hints:off --warnings:off --path:" &
        quoteShell(root / "src") & " --path:" & quoteShell(root / "deps" / "winim") &
        " --nimcache:" & quoteShell(dir / "cache") & " -o:" &
        quoteShell(dir / "MyLib.dll") & " " &
        quoteShell(root / "examples" / "mylib" / "mylib.nim")
    )
    doAssert code == 0, log

  build("")
  let bas = readFile(dir / "MyLib.bas")
  doAssert blockProblem(bas) == "", blockProblem(bas)
  doAssert elseProblem(bas) == "", elseProblem(bas)
  assertClean("mylib.nim", bas)
  # The hand-written module beside it imports like a generated one: ASCII with CRLF.
  # Saw fail first: with LF line ends this failed on the count.
  let usage = readFile(root / "examples" / "mylib" / "MyLib_Usage.bas")
  for c in usage:
    doAssert c in {'\r', '\n', ' ' .. '~'}, $c.ord
  doAssert usage.count('\n') == usage.count("\r\n"),
    "a line of MyLib_Usage.bas ends in LF only"
  doAssert "\r\nOption Explicit\r\n" in usage
  let m = parseJson(readFile(dir / "MyLib.json"))
  let entries = m["exports"]
  doAssert entries.len == 6
  proc entry(
      name: string,
      form: ExportForm,
      params: seq[ExportParam],
      res = etFloat64,
      shape = vsScalar,
      hasResult = true,
  ): ExportInfo =
    result = ExportInfo(
      name: name,
      form: form,
      params: params,
      hasResult: hasResult,
      resultKind: res,
      resultShape: shape,
    )

  let want = @[
    entry("addInts", efFunction, @[param("a", etInt32), param("b", etInt32)], etInt32),
    entry(
      "scaleBy",
      efFunction,
      @[param("values", etFloat64, vsTable), param("factor", etFloat64, default = "2")],
      etFloat64,
      vsTable,
    ),
    entry("summarize", efFunction, @[param("cells", etCell, vsTable)], etCell, vsTable),
    entry("greet", efFunction, @[param("name", etString, vsText)], etString, vsText),
    entry(
      "normalizeRows",
      efSub,
      @[param("values", etFloat64, vsTable, writeBack = true)],
      hasResult = false,
    ),
    entry("twice", efMap, @[param("c", etCell, vsCell)], etCell, vsCell),
  ]
  const nims = [
    @["int32", "int32"],
    @["seq[seq[float64]]", "float64"],
    @["seq[seq[Cell]]"],
    @["string"],
    @["var seq[seq[float64]]"],
    @["Cell"],
  ]
  for i, w in want:
    let e = entries[i]
    doAssert e["name"].getStr == w.name
    doAssert e["form"].getStr == $w.form, w.name
    doAssert e["symbol"].getStr == symbolFor(w), w.name & ": " & e["symbol"].getStr
    doAssert e["params"].len == w.params.len, w.name
    for k, p in w.params:
      let got = e["params"][k]
      doAssert got["name"].getStr == p.name
      doAssert got["nim"].getStr == nims[i][k], w.name & " " & got["nim"].getStr
      let vba =
        if p.shape in {vsScalar, vsText} and not p.writeBack:
          vbaType(p.kind)
        else:
          "Variant"
      doAssert got["vba"].getStr == vba, w.name & " " & p.name
      doAssert got["writeBack"].getBool == p.writeBack, w.name & " " & p.name
      doAssert got["default"].getStr == p.default, w.name & " " & p.name
    if w.hasResult:
      let vba =
        if w.resultShape in {vsScalar, vsText}:
          vbaType(w.resultKind)
        else:
          "Variant"
      doAssert e["result"]["vba"].getStr == vba, w.name
    else:
      doAssert e["result"].kind == JNull, w.name
  let excel = readFile(dir / "MyLib.json")
  build("-d:nimvbaHost=excel")
  doAssert readFile(dir / "MyLib.bas") == bas
  doAssert readFile(dir / "MyLib.json") == excel
  # Without parseHost support the first export of each new host fails to compile.
  const folderNames = [
    "ThisWorkbook", "MacroContainer", "CodeProject", "ActivePresentation",
    "VbaProject.otm", "nvs_folder",
  ]
  const folders = [
    "MacroContainer.Path", "CodeProject.Path", "ActivePresentation.Path",
    "Environ$(\"APPDATA\") & \"\\Microsoft\\Outlook\"", "nvs_folder",
  ]
  const locationAdvice = [
    "save this document or template", "use the local database folder",
    "save the active presentation", "put it beside VbaProject.otm", "call MyLib_Use",
  ]
  for host in vhWord .. vhOther:
    build("-d:nimvbaHost=" & $host)
    let text = readFile(dir / "MyLib.bas")
    let index = ord(host)
    doAssert "nvl_path = " & folders[index - 1] in text,
      $host & " used the wrong folder"
    doAssert locationAdvice[index - 1] in text, $host & " used the wrong location error"
    doAssert ("OneDriveDll" in text) == (host in {vhWord, vhPowerPoint}),
      $host & " used the wrong OneDrive rule"
    doAssert excelOnlyName(text).len == 0,
      $host & " module contains " & excelOnlyName(text)
    doAssert folderNames[index] notin bas, "Excel module contains " & folderNames[index]
    doAssert spec(host).fileNoun notin bas,
      "Excel module contains " & spec(host).fileNoun
    doAssert spec(host).program notin bas, "Excel module contains " & spec(host).program
    for other, folder in folderNames:
      if other != index:
        doAssert folder notin text, $host & " module contains " & folder
        let otherHost = VbaHost(other)
        if otherHost != host:
          doAssert spec(otherHost).fileNoun notin text,
            $host & " module contains " & spec(otherHost).fileNoun
          doAssert spec(otherHost).program notin text,
            $host & " module contains " & spec(otherHost).program
    doAssert blockProblem(text) == "", blockProblem(text)
    let program = ["Word", "Access", "PowerPoint", "Outlook", "this program"][index - 1]
    doAssert elseProblem(text, program) == "", elseProblem(text, program)
    assertClean("mylib.nim", text)
    let golden = "MyLib." & (if host == vhOther: "Other" else: program)
    checkGolden(golden & ".bas", text)
    let manifest = readFile(dir / "MyLib.json")
    checkGolden(golden & ".json", manifest)
    doAssert manifest ==
      excel.replace("\"host\": \"excel\"", "\"host\": \"" & $host & "\"")
  removeDir(dir)
