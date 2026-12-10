## nimvba/codegen — the files generated from the compile-time list of `nimvba/registry`.
##
## `renderBas` gives the whole text of the VBA module of a DLL: private `Declare`s of the
## stubs, one public `Function` or `Sub` per export, and the private helpers they share.
## Generated locals use the `nvl_` prefix, which an export or a parameter cannot start with.
## `renderManifest` gives the JSON manifest of the same list. Both are pure functions of the
## list, so they run at compile time and in tests.
##
## When a library is built, `{.vbaExport.}` writes `<Name>.bas` and `<Name>.json` beside the
## output file, named after it (`-o:out/MyLib.dll` gives `out/MyLib.bas` and
## `out/MyLib.json`), rewritten whole as each export is seen.

import std/[compilesettings, json, macros, os, sequtils, strutils, unicode]
import nimvba/[registry, types, vbanames]

const
  NimvbaVersion* = "0.2.0" ## the version the generated files name
  PassResultVariable* = false
    ## How a wrapper gets a Variant result: false (always valid VBA) lets the stub fill a
    ## local that is then assigned to the function's result, at the cost of one copy of an
    ## array; true passes the function's own result variable to the `Declare`.

  WrapWidth = 100 # preferred length of a generated line
  MaxLineLen = 1023 # VBA's limit
  MaxContinuations = 24 # VBA's limit for one logical line

# ---------------------------------------------------------------------------
# Lines
# ---------------------------------------------------------------------------

func layout(head: string; items: openArray[string]; tail: string; width: int;
    breakFirst: bool): seq[string] =
  ## `head & items.join(", ") & tail` on lines of about `width` characters, continued
  ## with ` _`.
  let indent = repeat(' ', head.len - head.strip(trailing = false).len + 4)
  var line = head
  if breakFirst:
    result.add line & " _"
    line = indent
  for i, item in items:
    let piece = if i < items.high: item & "," else: item & tail
    if line.len + piece.len + 3 > width and line.strip.len > 0 and (i > 0 or not breakFirst):
      result.add line.strip(leading = false) & " _"
      line = indent
    if line.len > 0 and line[^1] notin {' ', '('}:
      line.add ' '
    line.add piece
  if items.len == 0:
    line.add tail
  result.add line

func statement(head: string; items: openArray[string]; tail: string;
    breakFirst = false): seq[string] {.raises: [ValueError].} =
  ## `layout` at `WrapWidth`, or with longer lines when VBA's continuation limit requires.
  for width in [WrapWidth, MaxLineLen]:
    result = layout(head, items, tail, width, breakFirst)
    if result.len - 1 <= MaxContinuations and result.allIt(it.len <= MaxLineLen):
      return
  raise newException(ValueError, "the VBA line starting '" & head &
    "' is too long: VBA allows " & $MaxLineLen & " characters on a line and " &
    $MaxContinuations & " continuations")

func asciiLine(s: string): string =
  ## `s` for a VBA source line: one `?` for each character outside printable ASCII.
  for c in s:
    if c == '\t' or c in {' ' .. '~'}:
      result.add c
    elif (c.uint8 and 0xC0) != 0x80: # not a UTF-8 continuation byte
      result.add '?'

func commentLines(doc: string): seq[string] =
  ## `doc` as `'` lines. A line is cut to VBA's limit, and one that ends in ` _` gets a
  ## `.`: VBA would continue the comment onto the next line of code.
  if doc.len == 0:
    return
  for docLine in doc.splitLines:
    var rest = asciiLine(docLine).strip(leading = false)
    while true:
      var cut = rest
      if rest.len > MaxLineLen - 3:
        let space = rest.rfind(' ', 0, MaxLineLen - 3)
        cut = rest.substr(0, if space > 0: space - 1 else: MaxLineLen - 4)
      rest = rest.substr(cut.len).strip(trailing = false)
      cut = cut.strip(leading = false)
      if cut == "_" or cut.endsWith(" _"):
        cut.add '.'
      result.add (if cut.len == 0: "'" else: "' " & cut)
      if rest.len == 0:
        break

# ---------------------------------------------------------------------------
# One export
# ---------------------------------------------------------------------------

func isVariant(p: ExportParam): bool =
  ## Whether the parameter crosses as a `Variant`: a list, table, cell or write-back one.
  p.writeBack or p.shape in {vsList, vsTable, vsCell}

func resultType(e: ExportInfo): string =
  if e.resultShape in {vsScalar, vsText}: vbaType(e.resultKind) else: "Variant"

func declParam(p: ExportParam): string =
  if p.isVariant:
    "ByRef " & p.name & " As Variant"
  else:
    "ByVal " & p.name & " As " & ExportTypes[p.kind].declareType

func wrapperParam(p: ExportParam): string =
  if p.isVariant:
    return "ByRef " & p.name & " As Variant"
  result = "ByVal " & p.name & " As " & vbaType(p.kind)
  if p.default.len > 0:
    result = "Optional " & result & " = " & p.default

func freeName(name: string): string =
  ## A generated local or stub argument. `nvl_` is refused for an export or a parameter, so
  ## the name cannot equal a Declare, procedure, module variable, parameter or other local.
  "nvl_" & name

func vbaSignature*(e: ExportInfo): string =
  ## The wrapper's logical line: physical continuation lines joined with single spaces.
  var params: seq[string]
  for p in e.params:
    params.add wrapperParam(p)
  let kind = if e.form == efSub: "Sub" else: "Function"
  result = "Public " & kind & " " & e.name & "(" & params.join(", ") & ")"
  if e.form != efSub:
    result.add " As " & resultType(e)

func declareLines(e: ExportInfo; dll: string): seq[string] {.raises: [ValueError].} =
  var params: seq[string]
  for p in e.params:
    params.add declParam(p)
  params.add "ByRef " & freeName("result") & " As Variant"
  statement("Private Declare PtrSafe Function nv_" & e.name & " Lib \"" & dll &
    "\" Alias \"" & e.symbol & "\" (", params, ") As Long", breakFirst = true)

func callArgs(e: ExportInfo; names: openArray[string]; res: string): seq[string] =
  for i, p in e.params:
    if p.shape == vsText and not p.writeBack:
      result.add "StrPtr(" & names[i] & ")"
    else:
      result.add names[i]
  result.add res

func failCall(e: ExportInfo; res: string): string =
  "Fail \"" & e.name & "\", " & res

func checkedCall(e: ExportInfo; indent, keyword: string; names: openArray[string];
    res: string): seq[string] {.raises: [ValueError].} =
  statement(indent & keyword & " nv_" & e.name & "(", callArgs(e, names, res),
    ") <> 0 Then " & failCall(e, res))

func checkedBlock(e: ExportInfo; keyword: string; names: openArray[string];
    res: string): seq[string] {.raises: [ValueError].} =
  ## `If`/`ElseIf` with the call, the `Fail` on the following line.
  result = statement("    " & keyword & " nv_" & e.name & "(", callArgs(e, names, res),
    ") <> 0 Then")
  result.add "        " & failCall(e, res)

func rangeRead(e: ExportInfo; p: ExportParam): string =
  "RangeValues(" & p.name & ", \"" & e.name & "\", \"" & p.name & "\")"

func variantHelper(e: ExportInfo): seq[string] {.raises: [ValueError].} =
  ## For two or more `Variant` parameters: a private function that replaces one object by
  ## its values at a time and calls itself, so no array argument is copied. The result
  ## parameter is `nvl_slot`, never a local, so it cannot hide the wrapper's `nvl_r`.
  const slot = "nvl_slot"
  var params, names: seq[string]
  for p in e.params:
    params.add (if p.isVariant: "ByRef " & p.name & " As Variant" else:
      "ByVal " & p.name & " As " & vbaType(p.kind))
    names.add p.name
  params.add "ByRef " & slot & " As Variant"
  let self = "nvc_" & e.name
  let held = freeName("held")
  result = statement("Private Function " & self & "(", params, ") As Long")
  result.add "    Dim " & held & " As Variant"
  for i, p in e.params:
    if p.isVariant and not p.writeBack:
      var inner = names
      inner[i] = held
      inner.add slot
      result.add "    If IsObject(" & p.name & ") Then"
      result.add "        " & held & " = " & rangeRead(e, p)
      result.add statement("        " & self & " = " & self & "(", inner, ")")
      result.add "        Exit Function"
      result.add "    End If"
  result.add statement("    " & self & " = nv_" & e.name & "(", callArgs(e, names, slot), ")")
  result.add "End Function"

func wrapperLines(e: ExportInfo; passResult: bool): seq[string] {.raises: [ValueError].} =
  var params, names, objects: seq[string]
  var variants: seq[int]
  for i, p in e.params:
    params.add wrapperParam(p)
    names.add p.name
    if p.isVariant:
      variants.add i
  let kind = if e.form == efSub: "Sub" else: "Function"
  let tail = if e.form == efSub: ")" else: ") As " & resultType(e)
  let reads = variants.filterIt(not e.params[it].writeBack)
  let direct = passResult and e.form != efSub and resultType(e) == "Variant"
  let res = if direct: e.name else: freeName("r")
  let held = freeName("held")

  result = commentLines(e.doc)
  result.add statement("Public " & kind & " " & e.name & "(", params, tail)
  if reads.len == 1 and variants.len == 1:
    result.add "    Dim " & held & " As Variant"
  if not direct:
    result.add "    Dim " & res & " As Variant"
  result.add "    If Not ready Then Bind"
  for i in variants:
    let p = e.params[i]
    if p.writeBack:
      result.add "    If IsObject(" & p.name & ") Then NeedsVariable \"" & e.name &
        "\", \"" & p.name & "\""
  if variants.len == 1 and reads.len == 1:
    let p = e.params[reads[0]]
    var read = names
    read[reads[0]] = held
    result.add "    If IsObject(" & p.name & ") Then"
    result.add "        " & held & " = " & rangeRead(e, p)
    result.add checkedCall(e, "        ", "If", read, res)
    result.add checkedBlock(e, "ElseIf", names, res)
    result.add "    End If"
  elif reads.len > 0:
    var args = names
    args.add res
    result.add statement("    If nvc_" & e.name & "(", args, ") <> 0 Then " & failCall(e, res))
  else:
    result.add checkedCall(e, "    ", "If", names, res)
  if e.form != efSub and not direct:
    result.add "    " & e.name & " = " & res
  result.add "End " & kind
  if reads.len > 0 and variants.len > 1:
    result.add variantHelper(e)

# ---------------------------------------------------------------------------
# The module
# ---------------------------------------------------------------------------

func bindLines(module: string; exports: openArray[ExportInfo]): seq[string] =
  ## `Bind`: finds the DLL beside the workbook, loads it, refuses another copy already
  ## bound to the bare DLL name and checks that every export resolves. The copy check
  ## compares file paths, not the handles `LoadLibraryW` returns.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  result = @[
    "Private Sub Bind()",
    "    Dim nvl_path As String, nvl_bound As LongPtr, nvl_dll As LongPtr, nvl_stale As String",
    "    Dim nvl_bare As String",
    "    nvl_path = ThisWorkbook.Path",
    "    If LCase$(nvl_path) Like \"http://*\" Or LCase$(nvl_path) Like \"https://*\" Then",
    "        nvl_path = OneDriveDll(nvl_path)",
    "    Else",
    "        nvl_path = nvl_path & \"\\" & dll & "\"",
    "        If Not (nvl_path Like \"[A-Za-z]:\\*\" Or nvl_path Like \"\\\\*\") Then " &
      "Err.Raise 20001, " & m & ", LocationText(nvl_path)",
    "    End If",
    "    nvl_file = nvl_path",
    "    If GetFileAttributesW(StrPtr(nvl_path)) = -1 Then Err.Raise 20001, " & m &
    ", MissingText(nvl_path)",
    "    ' the file a bare Lib name is already bound to, if anything",
    "    nvl_bare = \"" & dll & "\"",
    "    nvl_bound = GetModuleHandleW(StrPtr(nvl_bare))",
    "    If nvl_bound <> 0 Then",
    "        If Not SameFile(nvl_bound, nvl_path) Then Err.Raise 20001, " & m &
    ", OtherCopyText(nvl_bound)",
    "    End If",
    "    nvl_dll = LoadLibraryW(StrPtr(nvl_path))",
    "    If nvl_dll = 0 Then Err.Raise 20001, " & m & ", LoadText(nvl_path, Err.LastDllError)",
    "    nvl_bound = GetModuleHandleW(StrPtr(nvl_bare))",
    "    If nvl_bound = 0 Or Not SameFile(nvl_bound, nvl_path) Then Err.Raise 20001, " & m &
    ", OtherCopyText(nvl_bound)"]
  for e in exports:
    result.add "    If GetProcAddress(nvl_dll, \"" & e.symbol &
      "\") = 0 Then nvl_stale = nvl_stale & \", " & e.name & "\""
  result.add [
    "    If Len(nvl_stale) > 0 Then Err.Raise 20002, " & m & ", StaleText(Mid$(nvl_stale, 3))",
    "    ready = True",
    "End Sub"]

func messageLines(module: string): seq[string] =
  ## The texts of `Bind`'s errors, and the path comparison that detects another copy.
  let dll = module & ".dll"
  @[
    "Private Function SameFile(ByVal handle As LongPtr, ByVal path As String) As Boolean",
    "    Dim nvl_buffer As String, nvl_loaded As String, nvl_wanted As String, nvl_len As Long",
    "    nvl_buffer = String$(32767, vbNullChar)",
    "    nvl_len = GetModuleFileNameW(handle, StrPtr(nvl_buffer), 32767)",
    "    If nvl_len = 0 Then Exit Function",
    "    nvl_loaded = Left$(nvl_buffer, nvl_len)",
    "    nvl_buffer = String$(32767, vbNullChar)",
    "    nvl_len = GetLongPathNameW(StrPtr(nvl_loaded), StrPtr(nvl_buffer), 32767)",
    "    If nvl_len > 0 And nvl_len < 32767 Then nvl_loaded = Left$(nvl_buffer, nvl_len)",
    "    nvl_buffer = String$(32767, vbNullChar)",
    "    nvl_len = GetLongPathNameW(StrPtr(path), StrPtr(nvl_buffer), 32767)",
    "    If nvl_len > 0 And nvl_len < 32767 Then",
    "        nvl_wanted = Left$(nvl_buffer, nvl_len)",
    "    Else",
    "        nvl_wanted = path",
    "    End If",
    "    SameFile = StrComp(nvl_loaded, nvl_wanted, vbTextCompare) = 0",
    "End Function",
    "Private Function LocationText(ByVal path As String) As String",
    "    LocationText = \"" & dll & " cannot be located: save this workbook beside it in a local folder (\" & _",
    "        path & \").\"",
    "End Function",
    "Private Function MissingText(ByVal path As String) As String",
    "    MissingText = \"" & dll & " was not found beside this workbook (\" & path & _",
    "        \"). Copy it into that folder.\"",
    "End Function",
    "Private Function LoadText(ByVal path As String, ByVal code As Long) As String",
    "    If code = 193 Then",
    "        LoadText = path & \" is not a 64-bit Windows library (Windows error 193).\"",
    "    Else",
    "        LoadText = path & \" could not be loaded (Windows error \" & code & \").\"",
    "    End If",
    "End Function",
    "Private Function OtherCopyText(ByVal bound As LongPtr) As String",
    "    Dim nvl_buffer As String, nvl_folder As String",
    "    nvl_buffer = String$(32767, vbNullChar)",
    "    nvl_folder = Left$(nvl_buffer, GetModuleFileNameW(bound, StrPtr(nvl_buffer), 32767))",
    "    If InStrRev(nvl_folder, \"\\\") > 0 Then nvl_folder = Left$(nvl_folder, " &
      "InStrRev(nvl_folder, \"\\\") - 1)",
    "    OtherCopyText = \"Another " & dll & " is already loaded from \" & nvl_folder & _",
    "        \". Close Excel, or keep one copy.\"",
    "End Function",
    "Private Function StaleText(ByVal names As String) As String",
    "    Dim nvl_verb As String",
    "    nvl_verb = \"is\"",
    "    If InStr(names, \",\") > 0 Then nvl_verb = \"are\"",
    "    StaleText = \"" & module & ".bas does not match " & dll &
    " (\" & names & \" changed or \" & nvl_verb & _",
    "        \" missing). Import the " & module & ".bas built with this DLL.\"",
    "End Function"]

func oneDriveLines(module: string): seq[string] =
  ## D34: for a workbook whose location is a web address, the DLL is looked for under each
  ## local OneDrive folder Windows names, at the longest tail of the address that exists.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  @[
    "Private Function OneDriveDll(ByVal address As String) As String",
    "    Dim nvl_parts() As String, nvl_folders() As String, nvl_count As Long, nvl_i As Long",
    "    Dim nvl_tail As Long, nvl_variable As Variant, nvl_root As String, nvl_seen As String",
    "    Dim nvl_candidate As String, nvl_found As String, nvl_other As String, nvl_longest As Long",
    "    nvl_parts = Split(Mid$(address, InStr(address, \"://\") + 3), \"/\")",
    "    ReDim nvl_folders(0 To UBound(nvl_parts) + 1)",
    "    For nvl_i = 1 To UBound(nvl_parts)",
    "        If Len(nvl_parts(nvl_i)) > 0 Then",
    "            nvl_count = nvl_count + 1",
    "            nvl_folders(nvl_count) = UrlDecode(nvl_parts(nvl_i))",
    "        End If",
    "    Next nvl_i",
    "    nvl_longest = -1",
    "    For Each nvl_variable In Array(\"OneDrive\", \"OneDriveCommercial\", " &
      "\"OneDriveConsumer\")",
    "        nvl_root = Environ$(CStr(nvl_variable))",
    "        If Right$(nvl_root, 1) = \"\\\" Then nvl_root = Left$(nvl_root, Len(nvl_root) - 1)",
    "        If Len(nvl_root) > 0 And InStr(1, nvl_seen, \"|\" & nvl_root & \"|\", " &
      "vbTextCompare) = 0 Then",
    "            nvl_seen = nvl_seen & \"|\" & nvl_root & \"|\"",
    "            For nvl_tail = nvl_count To 0 Step -1",
    "                nvl_candidate = nvl_root",
    "                For nvl_i = nvl_count - nvl_tail + 1 To nvl_count",
    "                    nvl_candidate = nvl_candidate & \"\\\" & nvl_folders(nvl_i)",
    "                Next nvl_i",
    "                nvl_candidate = nvl_candidate & \"\\" & dll & "\"",
    "                If GetFileAttributesW(StrPtr(nvl_candidate)) <> -1 Then",
    "                    If nvl_tail > nvl_longest Then",
    "                        nvl_found = nvl_candidate",
    "                        nvl_other = \"\"",
    "                        nvl_longest = nvl_tail",
    "                    ElseIf nvl_tail = nvl_longest And StrComp(nvl_found, nvl_candidate, " &
      "vbTextCompare) <> 0 Then",
    "                        nvl_other = nvl_candidate",
    "                    End If",
    "                    Exit For",
    "                End If",
    "            Next nvl_tail",
    "        End If",
    "    Next nvl_variable",
    "    If Len(nvl_other) > 0 Then",
    "        Err.Raise 20001, " & m & ", \"" & dll &
    " was found in two OneDrive folders (\" & nvl_found & _",
    "            \" and \" & nvl_other & \") for this workbook (\" & address & _",
    "            \"). Move the workbook and " & dll & " to a folder outside OneDrive.\"",
    "    End If",
    "    If nvl_longest < 0 Then",
    "        Err.Raise 20001, " & m & ", \"" & dll &
    " could not be found for a workbook opened from \" & _",
    "            \"OneDrive or SharePoint (\" & address & \"). Move the workbook and " & dll &
    " \" & _",
    "            \"to a folder outside OneDrive.\"",
    "    End If",
    "    OneDriveDll = nvl_found",
    "End Function",
    "' %XX escapes of a web address are UTF-8 bytes.",
    "Private Function UrlDecode(ByVal text As String) As String",
    "    Dim nvl_i As Long, nvl_value As Long, nvl_code As Long, nvl_more As Long",
    "    nvl_i = 1",
    "    Do While nvl_i <= Len(text)",
    "        If Mid$(text, nvl_i, 1) = \"%\" And Mid$(text, nvl_i + 1, 2) Like " &
      "\"[0-9A-Fa-f][0-9A-Fa-f]\" Then",
    "            nvl_value = CLng(\"&H\" & Mid$(text, nvl_i + 1, 2))",
    "            nvl_i = nvl_i + 3",
    "            If nvl_value >= &HF0 Then",
    "                nvl_code = nvl_value And &H7",
    "                nvl_more = 3",
    "            ElseIf nvl_value >= &HE0 Then",
    "                nvl_code = nvl_value And &HF",
    "                nvl_more = 2",
    "            ElseIf nvl_value >= &HC0 Then",
    "                nvl_code = nvl_value And &H1F",
    "                nvl_more = 1",
    "            ElseIf nvl_value >= &H80 Then",
    "                nvl_code = nvl_code * 64 + (nvl_value And &H3F)",
    "                nvl_more = nvl_more - 1",
    "            Else",
    "                nvl_code = nvl_value",
    "                nvl_more = 0",
    "            End If",
    "            If nvl_more = 0 Then",
    "                If nvl_code < &H10000 Then",
    "                    UrlDecode = UrlDecode & ChrW$(nvl_code)",
    "                Else",
    "                    nvl_code = nvl_code - &H10000",
    "                    UrlDecode = UrlDecode & ChrW$(&HD800& + nvl_code \\ &H400&) & _",
    "                        ChrW$(&HDC00& + (nvl_code And &H3FF&))",
    "                End If",
    "            End If",
    "        Else",
    "            UrlDecode = UrlDecode & Mid$(text, nvl_i, 1)",
    "            nvl_i = nvl_i + 1",
    "        End If",
    "    Loop",
    "End Function"]

func helperLines(module: string): seq[string] =
  let m = "\"" & module & "\""
  @[
    "Private Sub Fail(ByVal name As String, ByRef message As Variant)",
    "    Dim nvl_text As String",
    "    nvl_text = message",
    "    If Left$(nvl_text, Len(name) + 2) <> name & \": \" Then nvl_text = name & \": \" & nvl_text",
    "    message = Empty",
    "    Err.Raise 20003, " & m & ", nvl_text",
    "End Sub",
    "Private Function RangeValues(ByRef source As Variant, ByVal name As String, _",
    "    ByVal param As String) As Variant",
    "    If TypeName(source) <> \"Range\" Then",
    "        Err.Raise 20003, " & m & ", name & \": \" & param & \": a \" & TypeName(source) & _",
    "            \" is not a value or a Range\"",
    "    End If",
    "    RangeValues = source.Value2",
    "End Function",
    "Private Sub NeedsVariable(ByVal name As String, ByVal param As String)",
    "    Err.Raise 20003, " & m & ", name & \": \" & param & _",
    "        \": is changed in place; pass a Variant variable, not a Range (v = Range(...).Value2)\"",
    "End Sub"]

func toolLines(module: string; exports: openArray[ExportInfo]): seq[string] =
  ## `<module>_Put`, `<module>_Unload` and `<module>_SelfCheck`. The last calls two exports
  ## every nimvba DLL has, in the stub shape:
  ## `int32 __stdcall nimvba_about(VARIANT *result)`, `result` holding the text
  ## `built <date> <time>, nimvba <version>, Nim <version>, <build mode>`, and
  ## `int32 __stdcall nimvba_echo(VARIANT *value, VARIANT *result)`, `result` a copy of
  ## `value`.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  result = @[
    "Private Function IsList(ByRef value As Variant) As Boolean",
    "    Dim nvl_upper As Long, nvl_saved As Long, nvl_context As Long",
    "    Dim nvl_text As String, nvl_source As String, nvl_help As String",
    "    nvl_saved = Err.Number",
    "    nvl_text = Err.Description",
    "    nvl_source = Err.Source",
    "    nvl_help = Err.HelpFile",
    "    nvl_context = Err.HelpContext",
    "    On Error Resume Next",
    "    Err.Clear",
    "    nvl_upper = UBound(value, 2)",
    "    IsList = Err.Number <> 0",
    "    On Error GoTo 0",
    "    If nvl_saved <> 0 Then",
    "        Err.Number = nvl_saved",
    "        Err.Description = nvl_text",
    "        Err.Source = nvl_source",
    "        Err.HelpFile = nvl_help",
    "        Err.HelpContext = nvl_context",
    "    End If",
    "End Function",
    "' Writes value at anchor: a scalar to that cell, a list as one row, a table as it is.",
    "Public Sub " & module & "_Put(ByVal anchor As Range, ByRef value As Variant)",
    "    Dim nvl_rows As Long, nvl_columns As Long",
    "    nvl_rows = 1",
    "    nvl_columns = 1",
    "    If IsArray(value) Then",
    "        If IsList(value) Then",
    "            nvl_columns = UBound(value) - LBound(value) + 1",
    "        Else",
    "            nvl_rows = UBound(value, 1) - LBound(value, 1) + 1",
    "            nvl_columns = UBound(value, 2) - LBound(value, 2) + 1",
    "        End If",
    "    End If",
    "    anchor.Resize(nvl_rows, nvl_columns).Value2 = value",
    "End Sub",
    "' Frees the DLL so that it can be rebuilt; the next call loads it again.",
    "Public Sub " & module & "_Unload()",
    "    Dim nvl_dll As LongPtr, nvl_i As Long, nvl_bare As String",
    "    nvl_bare = \"" & dll & "\"",
    "    ready = False",
    "    For nvl_i = 1 To 1000",
    "        nvl_dll = GetModuleHandleW(StrPtr(nvl_bare))",
    "        If nvl_dll = 0 Then Exit Sub",
    "        If FreeLibrary(nvl_dll) = 0 Then Exit For",
    "    Next nvl_i",
    "    Err.Raise 20001, " & m & ", \"" & dll & " is still loaded. Close Excel to free it.\"",
    "End Sub",
    "Private Function SameTable(ByRef a As Variant, ByRef b As Variant) As Boolean",
    "    Dim nvl_i As Long, nvl_j As Long",
    "    If Not IsArray(b) Then Exit Function",
    "    If LBound(a, 1) <> LBound(b, 1) Or UBound(a, 1) <> UBound(b, 1) Then Exit Function",
    "    If LBound(a, 2) <> LBound(b, 2) Or UBound(a, 2) <> UBound(b, 2) Then Exit Function",
    "    For nvl_i = LBound(a, 1) To UBound(a, 1)",
    "        For nvl_j = LBound(a, 2) To UBound(a, 2)",
    "            If VarType(a(nvl_i, nvl_j)) <> VarType(b(nvl_i, nvl_j)) Then Exit Function",
    "            If a(nvl_i, nvl_j) <> b(nvl_i, nvl_j) Then Exit Function",
    "        Next nvl_j",
    "    Next nvl_i",
    "    SameTable = True",
    "End Function",
    "' Empty when text and a 2 x 3 table come back from the DLL as they went.",
    "Private Function EchoProblem() As String",
    "    Dim nvl_text As Variant, nvl_table(1 To 2, 1 To 3) As Variant",
    "    Dim nvl_sent As Variant, nvl_back As Variant",
    "    On Error GoTo failed",
    "    nvl_text = \"J\" & ChrW$(246) & \"rg\"",
    "    If nvs_echo(nvl_text, nvl_back) <> 0 Then",
    "        EchoProblem = nvl_back",
    "        Exit Function",
    "    End If",
    "    If VarType(nvl_back) <> vbString Then",
    "        EchoProblem = \"text did not come back as text\"",
    "        Exit Function",
    "    End If",
    "    If StrComp(nvl_back, nvl_text, vbBinaryCompare) <> 0 Then",
    "        EchoProblem = \"text came back changed\"",
    "        Exit Function",
    "    End If",
    "    nvl_table(1, 1) = 1.5",
    "    nvl_table(1, 2) = nvl_text",
    "    nvl_table(1, 3) = True",
    "    nvl_table(2, 1) = -3#",
    "    nvl_table(2, 2) = Empty",
    "    nvl_table(2, 3) = \"\"",
    "    nvl_sent = nvl_table",
    "    nvl_back = Empty",
    "    If nvs_echo(nvl_sent, nvl_back) <> 0 Then",
    "        EchoProblem = nvl_back",
    "    ElseIf Not SameTable(nvl_sent, nvl_back) Then",
    "        EchoProblem = \"the table came back changed\"",
    "    End If",
    "    Exit Function",
    "failed:",
    "    EchoProblem = Err.Description",
    "End Function",
    "Public Sub " & module & "_SelfCheck()",
    "    Dim nvl_report(0 To 5) As String, nvl_failure As String, nvl_problem As String",
    "    Dim nvl_bound As String, nvl_missing As String, nvl_about As Variant, nvl_dll As LongPtr",
    "    Dim nvl_bare As String, nvl_saved As Long, nvl_context As Long",
    "    Dim nvl_text As String, nvl_source As String, nvl_help As String",
    "    nvl_saved = Err.Number",
    "    nvl_text = Err.Description",
    "    nvl_source = Err.Source",
    "    nvl_help = Err.HelpFile",
    "    nvl_context = Err.HelpContext",
    "    nvl_report(0) = \"" & module & " self-check: Excel \" & Application.Version & " &
      "\" 64-bit\" & _",
    "        \"; workbook \" & ThisWorkbook.FullName",
    "    ready = False",
    "    On Error Resume Next",
    "    Err.Clear",
    "    Bind",
    "    If Err.Number <> 0 Then nvl_failure = Err.Description",
    "    On Error GoTo 0",
    "    nvl_bare = \"" & dll & "\"",
    "    nvl_dll = GetModuleHandleW(StrPtr(nvl_bare))",
    "    If nvl_dll = 0 Then",
    "        nvl_report(1) = \"DLL    \" & nvl_file & \" not loaded\"",
    "        nvl_report(2) = \"ABOUT  skipped\"",
    "        nvl_report(3) = \"BOUND  skipped\"",
    "        nvl_report(4) = \"ECHO   skipped\"",
    "    Else",
    "        nvl_report(1) = \"DLL    \" & nvl_file & \" found, loaded\"",
        "        On Error Resume Next",
        "        Err.Clear",
        "        If nvs_about(nvl_about) <> 0 Then nvl_problem = nvl_about",
        "        If Err.Number <> 0 Then nvl_problem = Err.Description",
        "        On Error GoTo 0",
    "        If Len(nvl_problem) = 0 Then",
    "            nvl_report(2) = \"ABOUT  " & dll & " \" & nvl_about",
    "        Else",
    "            nvl_report(2) = \"ABOUT  failed: \" & nvl_problem",
    "            If Len(nvl_failure) = 0 Then nvl_failure = nvl_problem",
    "        End If"]
  for e in exports:
    result.add "        If GetProcAddress(nvl_dll, \"" & e.symbol & "\") = 0 Then"
    result.add "            nvl_missing = nvl_missing & \" " & e.name & "\""
    result.add "        Else"
    result.add "            nvl_bound = nvl_bound & \" " & e.name & "\""
    result.add "        End If"
  result.add [
    "        If Len(nvl_missing) = 0 Then",
    "            nvl_report(3) = \"BOUND \" & nvl_bound",
    "        Else",
    "            nvl_report(3) = \"MISSING\" & nvl_missing",
    "            If Len(nvl_failure) = 0 Then nvl_failure = \"missing\" & nvl_missing",
    "        End If",
    "        nvl_problem = EchoProblem()",
    "        If Len(nvl_problem) = 0 Then",
    "            nvl_report(4) = \"ECHO   text and a 2 x 3 table went to the DLL and came back equal\"",
    "        Else",
    "            nvl_report(4) = \"ECHO   failed: \" & nvl_problem",
    "            If Len(nvl_failure) = 0 Then nvl_failure = nvl_problem",
    "        End If",
    "    End If",
    "    If Len(nvl_failure) = 0 Then",
    "        nvl_report(5) = \"RESULT ok\"",
    "    Else",
    "        nvl_report(5) = \"RESULT \" & nvl_failure",
    "    End If",
    "    Debug.Print Join(nvl_report, vbCrLf)",
    "    MsgBox Join(nvl_report, vbCrLf), vbInformation, \"" & module & " self-check\"",
    "    If nvl_saved <> 0 Then",
    "        Err.Number = nvl_saved",
    "        Err.Description = nvl_text",
    "        Err.Source = nvl_source",
    "        Err.HelpFile = nvl_help",
    "        Err.HelpContext = nvl_context",
    "    End If",
    "End Sub"]

func stubParam(p: ExportParam): string =
  ## A 32-bit stub parameter: `Variant`, with `Optional` and the default kept.
  result = "ByRef " & p.name & " As Variant"
  if p.default.len > 0:
    result = "Optional " & result & " = " & p.default

func publicStub(module, kind, name: string; params: openArray[string]): seq[string]
    {.raises: [ValueError].} =
  ## A public procedure 32-bit Excel can compile, whose only act is to raise 20001.
  let tail = if kind == "Sub": ")" else: ") As Variant"
  result = statement("Public " & kind & " " & name & "(", params, tail)
  result.add "    Err.Raise 20001, \"" & module & "\", \"" & module &
    ".dll is a 64-bit library and needs 64-bit Excel for Windows.\""
  result.add "End " & kind

func bitnessStubs(module: string; exports: openArray[ExportInfo]): seq[string]
    {.raises: [ValueError].} =
  ## The `#Else` of `#If Win64`: the same public names, each only raising 20001.
  for e in exports:
    var params: seq[string]
    for p in e.params:
      params.add stubParam(p)
    let kind = if e.form == efSub: "Sub" else: "Function"
    result.add publicStub(module, kind, e.name, params)
  result.add publicStub(module, "Sub", module & "_Put",
    ["ByRef anchor As Variant", "ByRef value As Variant"])
  result.add publicStub(module, "Sub", module & "_Unload", [])
  result.add publicStub(module, "Sub", module & "_SelfCheck", [])

func renderBas*(name: string; exports: openArray[ExportInfo]; source = "";
    passResult = PassResultVariable): string {.raises: [ValueError].} =
  ## The text of the VBA module `<name>` for `<name>.dll`, ASCII with CRLF line ends.
  ## `source` is the Nim file named in the header, when given. A character of a doc comment
  ## outside ASCII is written as `?`. Raises `ValueError` for a line VBA cannot hold.
  ## Declares, helpers and the real procedures are under `#If Win64`. The `#Else` repeats
  ## every public name as a `Variant` stub that only raises 20001, so 32-bit Excel compiles.
  let dll = name & ".dll"
  let origin = if source.len > 0: " from " & asciiLine(source) else: ""
  var lines = @[
    "Attribute VB_Name = \"" & name & "\"",
    "' Generated by nimvba " & NimvbaVersion & origin & " for " & dll &
      ". Do not edit: rebuild, then import again.",
    "Option Explicit",
    "#If Win64 Then",
    "Private Declare PtrSafe Function LoadLibraryW Lib \"kernel32\" (ByVal path As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetModuleHandleW Lib \"kernel32\" (ByVal name As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetProcAddress Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As String) As LongPtr",
    "Private Declare PtrSafe Function GetFileAttributesW Lib \"kernel32\" (ByVal path As LongPtr) As Long",
    "Private Declare PtrSafe Function GetModuleFileNameW Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As LongPtr, ByVal size As Long) As Long",
    "Private Declare PtrSafe Function GetLongPathNameW Lib \"kernel32\" ( _",
    "    ByVal shortPath As LongPtr, ByVal longPath As LongPtr, ByVal size As Long) As Long",
    "Private Declare PtrSafe Function FreeLibrary Lib \"kernel32\" (ByVal dll As LongPtr) As Long"]
  for e in exports:
    lines.add declareLines(e, dll)
  lines.add [
    "Private Declare PtrSafe Function nvs_about Lib \"" & dll & "\" Alias \"nimvba_about\" ( _",
    "    ByRef result As Variant) As Long",
    "Private Declare PtrSafe Function nvs_echo Lib \"" & dll & "\" Alias \"nimvba_echo\" ( _",
    "    ByRef value As Variant, ByRef result As Variant) As Long",
    "Private ready As Boolean",
    "Private nvl_file As String"]
  for e in exports:
    lines.add wrapperLines(e, passResult)
  lines.add bindLines(name, exports)
  lines.add messageLines(name)
  lines.add oneDriveLines(name)
  lines.add helperLines(name)
  lines.add toolLines(name, exports)
  lines.add "#Else"
  lines.add bitnessStubs(name, exports)
  lines.add "#End If"
  for line in lines:
    if line.len > MaxLineLen:
      raise newException(ValueError, "a generated VBA line is longer than " & $MaxLineLen &
        " characters: " & line.substr(0, 60))
  lines.join("\r\n") & "\r\n"

# ---------------------------------------------------------------------------
# The manifest
# ---------------------------------------------------------------------------

func validUtf8(s: string): string =
  ## `s` with each byte that is not part of valid UTF-8 replaced by U+FFFD.
  var rest = s
  while true:
    let bad = validateUtf8(rest)
    if bad < 0:
      result.add rest
      return
    result.add rest.substr(0, bad - 1)
    result.add "�"
    rest = rest.substr(bad + 1)

func asciiJson(s: string): string =
  ## `s`, valid JSON text, with every character outside ASCII as `\uXXXX` escapes.
  for r in s.runes:
    var cp = int(r)
    if cp < 128:
      result.add char(cp)
    elif cp < 0x10000:
      result.add "\\u" & toHex(cp, 4)
    else:
      cp -= 0x10000
      result.add "\\u" & toHex(0xD800 + (cp shr 10), 4)
      result.add "\\u" & toHex(0xDC00 + (cp and 0x3FF), 4)

proc manifestEntry(e: ExportInfo): JsonNode =
  var params = newJArray()
  for p in e.params:
    params.add %*{"name": p.name, "nim": validUtf8(p.nimType),
      "vba": (if p.isVariant: "Variant" else: vbaType(p.kind)), "writeBack": p.writeBack,
      "default": validUtf8(p.default)}
  var res = newJNull()
  if e.form != efSub:
    res = %*{"nim": validUtf8(e.resultNimType), "vba": resultType(e)}
  %*{"name": e.name, "symbol": e.symbol, "form": $e.form, "doc": validUtf8(e.doc),
    "params": params, "result": res, "vbaSignature": vbaSignature(e)}

func renderManifest*(name: string; exports: openArray[ExportInfo]): string =
  ## The text of `<name>.json`: `dll`, `module`, the `nimvba` version and per export `name`,
  ## `symbol`, `form`, `doc`, `params` (`name`, `nim`, `vba`, `writeBack`, `default`: the VBA
  ## literal, "" for none), `result` (`nim`, `vba`; null for a Sub) and `vbaSignature`, the
  ## wrapper's logical line: physical continuation lines joined with single spaces, not one
  ## physical `.bas` line. Keys are in that order; the text is ASCII (other
  ## characters are `\uXXXX` escapes) with CRLF line ends.
  var list = newJArray()
  for e in exports:
    list.add manifestEntry(e)
  let root = %*{"dll": name & ".dll", "module": name, "nimvba": NimvbaVersion, "exports": list}
  asciiJson(root.pretty).replace("\n", "\r\n") & "\r\n"

# ---------------------------------------------------------------------------
# The compile-time hook of `{.vbaExport.}`
# ---------------------------------------------------------------------------

proc makeDir(dir: string; at: NimNode) {.compileTime.} =
  ## The compiler creates the output folder only when it links, after this module's files
  ## are written, and its VM has no `createDir`: the host's shell makes it.
  if dirExists(dir):
    return
  # The target's `hostOS` says nothing about this machine; its library path does.
  let windowsHost = querySetting(SingleValueSetting.libPath).substr(1, 1) == ":"
  let command =
    if windowsHost: "cmd /c mkdir " & quoteShellWindows(dir.replace('/', '\\'))
    else: "mkdir -p " & quoteShellPosix(dir)
  let (output, code) = gorgeEx(command)
  if code != 0:
    error("{.vbaExport.} could not create the output folder " & dir & ": " & output, at)

proc writeOut(path, text: string; at: NimNode) {.compileTime.} =
  ## A path that is a directory is a compile error at `at`, naming the path and the reason.
  ## `writeFile`'s `IOError` is not catchable in the compiler VM: it is a stack trace, so
  ## this check has to run before the write.
  if dirExists(path):
    error("{.vbaExport.} could not write " & path & ": Is a directory", at)
  else:
    writeFile(path, text)

proc writeVbaFiles*(procDef: NimNode) {.compileTime.} =
  ## Called by `{.vbaExport.}` once the proc is in the list. In a library build it refuses,
  ## at the proc's line, a name the VBA module cannot hold, then writes `<Name>.bas` and
  ## `<Name>.json`, `<Name>` being the output file's base name, with every export so far.
  ## Nothing is checked or written unless the output is a library. A path that cannot be
  ## written is a compile error at that same line.
  if appType != "lib":
    return
  let module = querySetting(SingleValueSetting.outFile).splitFile.name
  let exports = vbaExports()
  var why = moduleNameProblem(module)
  if why.len == 0:
    why = exportNameProblem(exports[^1], module)
  if why.len > 0:
    error("{.vbaExport.} " & why, procDef)
  var bas, manifest = ""
  try:
    bas = renderBas(module, exports,
      querySetting(SingleValueSetting.projectFull).extractFilename)
    manifest = renderManifest(module, exports)
  except ValueError as e:
    error("{.vbaExport.} " & e.msg, procDef)
  let dir = querySetting(SingleValueSetting.outDir)
  makeDir(dir, procDef)
  writeOut(dir & "/" & module & ".bas", bas, procDef)
  writeOut(dir & "/" & module & ".json", manifest, procDef)
