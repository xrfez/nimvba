## `renderBas` against golden files in tests/golden, built from `ExportInfo` values by hand,
## compared byte for byte. To regenerate them after an intended change, run
## `NIMVBA_UPDATE_GOLDEN=1 nim test tcodegen` and read the diff.
##
## Checking runtime TMPDIR instead of basPath misses the generated .bas file when TMPDIR differs.
## Saw fail first: leaving a wrapper's `Optional ... = <default>` out, or the Declare of an
## export, changes the golden text; so does a changed or missing Bind message, OneDrive search, `_Put`, `_Unload` or `_SelfCheck`.
## Dropping the `\\u` escaping or the UTF-8 repair fails `manifest_is_valid_ascii_json_for_any_doc`. Skipping the keyword check lets
## `keyword.nim` compile.

import std/[assertions, json, math, os, osproc, strutils]
import nimvba/[registry, types]
import nimvba/exports
import nimvba/codegen
import nimvba/vbanames

# Set a fresh DLL name so these tests are independent of texports state.
setVbaDllName("codegen_test.dll")

proc nimPow*(base, exp: int32): int32 {.vbaExport.} =
  var r = 1'i32
  for _ in 1 .. exp:
    r *= base
  r

proc nimSqrt*(x: float64): float64 {.vbaExport.} =
  sqrt(x)

# Compile and read the module in the temporary directory assigned to this test.
const basPath = getTempDir() / "out_codegen_test.bas"
generateVbaModule(basPath, dllName = "codegen_test.dll")

# ---------------------------------------------------------------------------
# Runtime tests — read back the written file and check its contents.
# ---------------------------------------------------------------------------

let basContent = readFile(basPath)

block output_file_exists:
  doAssert fileExists(basPath)

block file_contains_option_explicit:
  doAssert "Option Explicit" in basContent

block nimvbaInit_sub_is_present:
  doAssert "nimvbaInit" in basContent

block nimvbaDeinit_sub_is_present:
  doAssert "nimvbaDeinit" in basContent

block nimPow_appears_as_function_returning_long:
  doAssert "nimPow" in basContent
  doAssert "Function" in basContent
  doAssert "Long" in basContent

block nimSqrt_appears_as_function_returning_double:
  doAssert "nimSqrt" in basContent
  doAssert "Double" in basContent

block dll_name_is_embedded:
  doAssert "codegen_test.dll" in basContent

# ---------------------------------------------------------------------------
# Golden files
# ---------------------------------------------------------------------------

func param(name: string; kind: ExportType; shape = vsScalar; writeBack = false;
    default = ""; nimType = ""): ExportParam =
  ExportParam(name: name, nimType: if nimType.len > 0: nimType else: $kind, kind: kind,
    shape: shape, writeBack: writeBack, default: default)

func anExport(name: string; params: seq[ExportParam]; form = efFunction; doc = "";
    res = etFloat64; shape = vsScalar; nimType = ""): ExportInfo =
  var info = ExportInfo(name: name, doc: doc, form: form, params: params,
    hasResult: form != efSub)
  if info.hasResult:
    info.resultKind = res
    info.resultShape = shape
    info.resultNimType = if nimType.len > 0: nimType else: $res
  info.symbol = name & "_0123abcd"
  info

func goldenExports(): seq[ExportInfo] =
  @[
    anExport("addInts", @[param("a", etInt32), param("b", etInt32)], res = etInt32,
      doc = "Adds two whole numbers."),
    anExport("scaleBy", @[param("values", etFloat64, vsTable, nimType = "seq[seq[float64]]"),
      param("factor", etFloat64, default = "2")], res = etFloat64, shape = vsTable,
      doc = "Multiplies every number."),
    anExport("summarize", @[param("cells", etFloat64, vsTable, nimType = "seq[seq[Cell]]")],
      shape = vsTable, doc = "Counts the numbers; the answer has its own shape."),
    anExport("greet", @[param("name", etString, vsText)], res = etString, shape = vsText,
      doc = "Text in, text out.\nSecond line, ends _"),
    anExport("normalizeRows", @[param("values", etFloat64, vsTable, writeBack = true)],
      form = efSub, doc = "Rewrites the caller's variable."),
    anExport("twice", @[param("c", etFloat64, vsCell, nimType = "Cell")], form = efMap,
      shape = vsCell),
    anExport("typed", @[param("i", etInt16), param("l", etInt64), param("n", etInt),
      param("u", etUInt8), param("s", etFloat32), param("flag", etBool),
      param("label", etString, vsText, default = "\"x\"")], res = etInt64),
    anExport("isIt", @[], res = etBool),
    anExport("combine", @[param("first", etString, vsList, nimType = "seq[string]"),
      param("second", etFloat64, vsList, nimType = "seq[float64]"),
      param("into", etFloat64, vsList, writeBack = true), param("sep", etString, vsText)],
      res = etString, shape = vsList),
    anExport("r", @[param("held", etFloat64, vsTable), param("result", etFloat64)],
      res = etFloat32),
    anExport("longNames", @[
      param("theFirstParameterWithAVeryLongName", etFloat64),
      param("theSecondParameterWithAVeryLongName", etFloat64),
      param("theThirdParameterWithAVeryLongName", etFloat64),
      param("theFourthParameterWithAVeryLongName", etFloat64)], form = efSub)]

const goldenDir = currentSourcePath().parentDir / "golden"

proc checkGolden(file, text: string) =
  let path = goldenDir / file
  if existsEnv("NIMVBA_UPDATE_GOLDEN"):
    writeFile(path, text)
  let want = readFile(path)
  if text != want:
    let got = text.splitLines
    let lines = want.splitLines
    for i in 0 ..< max(got.len, lines.len):
      let a = if i < got.len: got[i] else: "<end>"
      let b = if i < lines.len: lines[i] else: "<end>"
      doAssert a == b, file & " line " & $(i + 1) & ": got '" & a & "', golden '" & b & "'"
    doAssert false, file & " differs in line ends"

block golden_module:
  checkGolden("MyLib.bas", renderBas("MyLib", goldenExports(), "mylib.nim"))

block passing_the_result_variable:
  let direct = renderBas("MyLib", goldenExports(), "mylib.nim", passResult = true)
  checkGolden("MyLibDirect.bas", direct)

block bind_messages_are_the_failure_table:
  let text = renderBas("MyLib", goldenExports())
  for needle in [
      "\"MyLib.dll is a 64-bit library and needs 64-bit Excel for Windows.\"",
      "MyLib.dll was not found beside this workbook (\" & path & _",
      "\"). Copy it into that folder.\"",
      " is not a 64-bit Windows library (Windows error 193).\"",
      "\"Another MyLib.dll is already loaded from \" & folder",
      "\". Close Excel, or keep one copy.\"",
      "\"MyLib.bas does not match MyLib.dll (\" & names & \" changed or \"",
      "Import the MyLib.bas built with this DLL.",
      "Err.Raise 20002, \"MyLib\", StaleText(", "#If Not Win64 Then"]:
    doAssert needle in text, needle

block web_address_is_looked_up_in_the_onedrive_folders:
  let text = renderBas("MyLib", goldenExports())
  for needle in [
      "path = OneDriveDll(path)",
      "Array(\"OneDrive\", \"OneDriveCommercial\", \"OneDriveConsumer\")",
      "For tail = count To 0 Step -1",
      "folders(count) = UrlDecode(parts(i))",
      "could not be found for a workbook opened from",
      "was found in two OneDrive folders"]:
    doAssert needle in text, needle

block put_unload_and_self_check:
  let text = renderBas("MyLib", goldenExports())
  for needle in [
      "Public Sub MyLib_Put(ByVal anchor As Range, ByRef value As Variant)",
      "    anchor.Resize(rows, columns).Value2 = value\r\nEnd Sub",
      "Public Sub MyLib_Unload()", "If FreeLibrary(dll) = 0 Then Exit For",
      "    ready = False\r\n    For i = 1 To 1000",
      "Alias \"nimvba_about\"", "Alias \"nimvba_echo\"",
      "Public Sub MyLib_SelfCheck()", "report(5) = \"RESULT ok\"",
      "report(3) = \"BOUND \" & bound", "report(3) = \"MISSING\" & missing",
      "text and a 2 x 3 table went to the DLL and came back equal",
      "MsgBox Join(report, vbCrLf)", "Debug.Print Join(report, vbCrLf)"]:
    doAssert needle in text, needle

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
  doAssert ("\"" & NimvbaVersion & "\"") in nimble

block every_export_has_declare_wrapper_and_bind_line:
  let text = renderBas("MyLib", goldenExports())
  for e in goldenExports():
    doAssert ("Lib \"MyLib.dll\" Alias \"" & e.symbol & "\"") in text, e.name
    doAssert ("Public " & (if e.form == efSub: "Sub " else: "Function ") & e.name & "(") in text, e.name
    doAssert ("GetProcAddress(dll, \"" & e.symbol & "\")") in text, e.name

block continuation_limit:
  var params: seq[ExportParam]
  for i in 1 .. 900:
    params.add param("parameterNumber" & $i, etFloat64)
  doAssertRaises ValueError:
    discard renderBas("MyLib", [anExport("many", params)])

# ---------------------------------------------------------------------------
# Names VBA cannot hold
# ---------------------------------------------------------------------------

block cell_references_keywords_and_module_names:
  for name in ["a1", "A1", "XFD1048576", "r1c1", "RC2", "R2C", "Double", "select", "Bind",
      "ready", "MyLib", "mylib_put", "MyLib_Unload", "MyLib_SelfCheck", "nv_x", "Environ",
      "caf\u00e9", "x" & repeat('y', 260)]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib").len > 0, name
  for name in ["a", "XFE1", "A0", "A1048577", "AAAA1", "rc", "total1x", "name", "text", "c"]:
    doAssert exportNameProblem(anExport(name, @[]), "MyLib") == "", name
  for module in ["", "1lib", "my-lib", "my.lib", "Double", repeat('m', 32)]:
    doAssert moduleNameProblem(module).len > 0, module
  doAssert moduleNameProblem("m" & repeat('y', 30)) == ""

block parameter_names:
  proc problemOf(params: seq[ExportParam]): string =
    exportNameProblem(anExport("f", params), "MyLib")
  doAssert "'b1' is a cell reference" in problemOf(@[param("b1", etInt32)])
  doAssert "'Sub' is a VBA keyword" in problemOf(@[param("Sub", etInt32)])
  doAssert "same name as the proc" in problemOf(@[param("F", etInt32)])
  doAssert "same name as parameter 'ab'" in
    problemOf(@[param("ab", etInt32), param("aB", etInt32)])
  doAssert "the generated module uses" in problemOf(@[param("strPtr", etInt32)])
  doAssert "no default but follows 'x'" in
    problemOf(@[param("x", etInt32, default = "1"), param("y", etInt32)])
  doAssert problemOf(@[param("left", etInt32), param("y", etInt32, default = "1")]) == ""

proc nimCheck(dir, name, source, flags: string): (string, int) =
  let path = dir / name & ".nim"
  writeFile(path, "import nimvba/exports\n" & source)
  let root = currentSourcePath().parentDir.parentDir
  execCmdEx(quoteShell(getCurrentCompilerExe()) & " check --hints:off --warnings:off " &
    flags & " --path:" & quoteShell(root / "src") & " --path:" &
    quoteShell(root / "deps" / "winim") & " --nimcache:" & quoteShell(dir / name & "-cache") &
    " " & quoteShell(path))

block refusals_at_the_proc_line:
  let dir = getTempDir() / "nimvba-tcodegen-" & $getCurrentProcessId()
  createDir(dir)
  const ok = "proc fine(a: int32) {.vbaExport.} = discard\n"
  for (name, source, flags, needle, line) in [
      ("keyword", ok & "proc `end`(a: int32) {.vbaExport.} = discard\n", "--app:lib -o:Kit.dll",
        "'end' is a VBA keyword", 3),
      ("cell", ok & "proc total(b2: int32) {.vbaExport.} = discard\n", "--app:lib -o:Kit.dll",
        "parameter 'b2' is a cell reference", 3),
      ("helper", "proc Kit_Put() {.vbaExport.} = discard\n", "--app:lib -o:Kit.dll",
        "'Kit_Put' is the name of a procedure the module generates", 2),
      ("module", ok & ok.replace("fine", "other"), "--app:lib -o:my-lib.dll",
        "the DLL name 'my-lib' (from -o) is not a VBA module name", 2)]:
    let (output, code) = nimCheck(dir, name, source, flags)
    doAssert code != 0, name & " compiled:\n" & output
    doAssert needle in output, name & ":\n" & output
    doAssert name & ".nim(" & $line & ", " in output, name & ":\n" & output
  # Outside a library no module is written, so no name is refused.
  let (output, code) = nimCheck(dir, "exe", "proc total(b2: int32) {.vbaExport.} = discard\n", "")
  doAssert code == 0, output
  removeDir(dir)

block module_is_ascii_with_crlf_and_short_lines:
  let long = "J\u00F6rg \u{1F600} " & repeat("word ", 400) & repeat('z', 2000)
  var params: seq[ExportParam]
  for i in 1 .. 600:
    params.add param("parameterNumber" & $i, etFloat64)
  let text = renderBas("MyLib", [anExport("f", @[], doc = long), anExport("g", @[], doc = "a _"),
    anExport("many", params)], "caf\u00E9.nim")
  for c in text:
    doAssert c in {'\r', '\n', ' ' .. '~'}, $c.ord
  doAssert text.count('\n') == text.count("\r\n")
  doAssert "' J?rg ? word" in text
  doAssert " from caf?.nim for" in text
  doAssert "' a _.\r\n" in text
  var continued = 0
  for line in text.split("\r\n"):
    doAssert line.len <= 1023, $line.len
    continued = if line.endsWith(" _"): continued + 1 else: 0
    doAssert continued <= 24, line
