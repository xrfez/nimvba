## nimvba/codegen — the files generated from the compile-time list of `nimvba/registry`.
##
## `renderBas` gives the whole text of the VBA module of a DLL: private `Declare`s of the
## stubs, one public `Function` or `Sub` per export, and the private helpers they share.
## It is a pure function of the export list, so it runs at compile time and in tests.
##
## The older `generateVbaModule` writes only `Declare` lines. Example::
##
##   generateVbaModule("MyLib.bas", dllName = "MyLib.dll")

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

func freeName(e: ExportInfo; name: string): string =
  ## `name` for a local or a stub argument, prefixed when a parameter or the export uses it.
  if cmpIgnoreCase(name, e.name) == 0 or
      e.params.anyIt(cmpIgnoreCase(it.name, name) == 0):
    "nv_" & name
  else:
    name

func vbaSignature*(e: ExportInfo): string =
  ## The first line of the export's wrapper, unwrapped.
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
  params.add "ByRef " & freeName(e, "result") & " As Variant"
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

func variantHelper(e: ExportInfo; res: string): seq[string] {.raises: [ValueError].} =
  ## For two or more `Variant` parameters: a private function that replaces one object by
  ## its values at a time and calls itself, so no array argument is copied.
  var params, names: seq[string]
  for p in e.params:
    params.add (if p.isVariant: "ByRef " & p.name & " As Variant" else:
      "ByVal " & p.name & " As " & vbaType(p.kind))
    names.add p.name
  params.add "ByRef " & res & " As Variant"
  let self = "nvc_" & e.name
  let held = freeName(e, "held")
  result = statement("Private Function " & self & "(", params, ") As Long")
  result.add "    Dim " & held & " As Variant"
  for i, p in e.params:
    if p.isVariant and not p.writeBack:
      var inner = names
      inner[i] = held
      inner.add res
      result.add "    If IsObject(" & p.name & ") Then"
      result.add "        " & held & " = " & rangeRead(e, p)
      result.add statement("        " & self & " = " & self & "(", inner, ")")
      result.add "        Exit Function"
      result.add "    End If"
  result.add statement("    " & self & " = nv_" & e.name & "(", callArgs(e, names, res), ")")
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
  let res = if direct: e.name else: freeName(e, "r")
  let held = freeName(e, "held")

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
    result.add variantHelper(e, freeName(e, "r"))

# ---------------------------------------------------------------------------
# The module
# ---------------------------------------------------------------------------

func bindLines(module: string; exports: openArray[ExportInfo]): seq[string] =
  ## `Bind`: finds the DLL beside the workbook, loads it, refuses another copy already
  ## loaded and checks that every export resolves.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  result = @[
    "Private Sub Bind()",
    "    Dim path As String, bound As LongPtr, dll As LongPtr, stale As String",
    "#If Not Win64 Then",
    "    Err.Raise 20001, " & m & ", \"" & dll & " is a 64-bit library and needs 64-bit Excel for Windows.\"",
    "#End If",
    "    path = ThisWorkbook.Path",
    "    If LCase$(path) Like \"http://*\" Or LCase$(path) Like \"https://*\" Then",
    "        path = OneDriveDll(path)",
    "    Else",
    "        path = path & \"\\" & dll & "\"",
    "        If Not (path Like \"[A-Za-z]:\\*\" Or path Like \"\\\\*\") Then Err.Raise 20001, " &
      m & ", LocationText(path)",
    "    End If",
    "    nv_path = path",
    "    If GetFileAttributesW(StrPtr(path)) = -1 Then Err.Raise 20001, " & m &
    ", MissingText(path)",
    "    ' what a bare Lib name is already bound to, if anything",
    "    bound = GetModuleHandleW(StrPtr(\"" & dll & "\"))",
    "    dll = LoadLibraryW(StrPtr(path))",
    "    If dll = 0 Then Err.Raise 20001, " & m & ", LoadText(path, Err.LastDllError)",
    "    If bound <> 0 And bound <> dll Then Err.Raise 20001, " & m & ", OtherCopyText(bound)"]
  for e in exports:
    result.add "    If GetProcAddress(dll, \"" & e.symbol & "\") = 0 Then stale = stale & \", " &
      e.name & "\""
  result.add [
    "    If Len(stale) > 0 Then Err.Raise 20002, " & m & ", StaleText(Mid$(stale, 3))",
    "    ready = True",
    "End Sub"]

func messageLines(module: string): seq[string] =
  ## The texts of `Bind`'s errors.
  let dll = module & ".dll"
  @[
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
    "    Dim buffer As String, folder As String",
    "    buffer = String$(32767, vbNullChar)",
    "    folder = Left$(buffer, GetModuleFileNameW(bound, StrPtr(buffer), 32767))",
    "    If InStrRev(folder, \"\\\") > 0 Then folder = Left$(folder, InStrRev(folder, \"\\\") - 1)",
    "    OtherCopyText = \"Another " & dll & " is already loaded from \" & folder & _",
    "        \". Close Excel, or keep one copy.\"",
    "End Function",
    "Private Function StaleText(ByVal names As String) As String",
    "    Dim verb As String",
    "    verb = \"is\"",
    "    If InStr(names, \",\") > 0 Then verb = \"are\"",
    "    StaleText = \"" & module & ".bas does not match " & dll &
    " (\" & names & \" changed or \" & verb & _",
    "        \" missing). Import the " & module & ".bas built with this DLL.\"",
    "End Function"]

func oneDriveLines(module: string): seq[string] =
  ## D34: for a workbook whose location is a web address, the DLL is looked for under each
  ## local OneDrive folder Windows names, at the longest tail of the address that exists.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  @[
    "Private Function OneDriveDll(ByVal address As String) As String",
    "    Dim parts() As String, folders() As String, count As Long, i As Long, tail As Long",
    "    Dim variable As Variant, root As String, seen As String, candidate As String",
    "    Dim found As String, other As String, longest As Long",
    "    parts = Split(Mid$(address, InStr(address, \"://\") + 3), \"/\")",
    "    ReDim folders(0 To UBound(parts) + 1)",
    "    For i = 1 To UBound(parts)",
    "        If Len(parts(i)) > 0 Then",
    "            count = count + 1",
    "            folders(count) = UrlDecode(parts(i))",
    "        End If",
    "    Next i",
    "    longest = -1",
    "    For Each variable In Array(\"OneDrive\", \"OneDriveCommercial\", \"OneDriveConsumer\")",
    "        root = Environ$(CStr(variable))",
    "        If Right$(root, 1) = \"\\\" Then root = Left$(root, Len(root) - 1)",
    "        If Len(root) > 0 And InStr(1, seen, \"|\" & root & \"|\", vbTextCompare) = 0 Then",
    "            seen = seen & \"|\" & root & \"|\"",
    "            For tail = count To 0 Step -1",
    "                candidate = root",
    "                For i = count - tail + 1 To count",
    "                    candidate = candidate & \"\\\" & folders(i)",
    "                Next i",
    "                candidate = candidate & \"\\" & dll & "\"",
    "                If GetFileAttributesW(StrPtr(candidate)) <> -1 Then",
    "                    If tail > longest Then",
    "                        found = candidate",
    "                        other = \"\"",
    "                        longest = tail",
    "                    ElseIf tail = longest And StrComp(found, candidate, vbTextCompare) <> 0 Then",
    "                        other = candidate",
    "                    End If",
    "                    Exit For",
    "                End If",
    "            Next tail",
    "        End If",
    "    Next variable",
    "    If Len(other) > 0 Then",
    "        Err.Raise 20001, " & m & ", \"" & dll &
    " was found in two OneDrive folders (\" & found & _",
    "            \" and \" & other & \") for this workbook (\" & address & _",
    "            \"). Move the workbook and " & dll & " to a folder outside OneDrive.\"",
    "    End If",
    "    If longest < 0 Then",
    "        Err.Raise 20001, " & m & ", \"" & dll &
    " could not be found for a workbook opened from \" & _",
    "            \"OneDrive or SharePoint (\" & address & \"). Move the workbook and " & dll &
    " \" & _",
    "            \"to a folder outside OneDrive.\"",
    "    End If",
    "    OneDriveDll = found",
    "End Function",
    "' %XX escapes of a web address are UTF-8 bytes.",
    "Private Function UrlDecode(ByVal text As String) As String",
    "    Dim i As Long, value As Long, code As Long, more As Long",
    "    i = 1",
    "    Do While i <= Len(text)",
    "        If Mid$(text, i, 1) = \"%\" And Mid$(text, i + 1, 2) Like \"[0-9A-Fa-f][0-9A-Fa-f]\" Then",
    "            value = CLng(\"&H\" & Mid$(text, i + 1, 2))",
    "            i = i + 3",
    "            If value >= &HF0 Then",
    "                code = value And &H7",
    "                more = 3",
    "            ElseIf value >= &HE0 Then",
    "                code = value And &HF",
    "                more = 2",
    "            ElseIf value >= &HC0 Then",
    "                code = value And &H1F",
    "                more = 1",
    "            ElseIf value >= &H80 Then",
    "                code = code * 64 + (value And &H3F)",
    "                more = more - 1",
    "            Else",
    "                code = value",
    "                more = 0",
    "            End If",
    "            If more = 0 Then",
    "                If code < &H10000 Then",
    "                    UrlDecode = UrlDecode & ChrW$(code)",
    "                Else",
    "                    code = code - &H10000",
    "                    UrlDecode = UrlDecode & ChrW$(&HD800& + code \\ &H400&) & _",
    "                        ChrW$(&HDC00& + (code And &H3FF&))",
    "                End If",
    "            End If",
    "        Else",
    "            UrlDecode = UrlDecode & Mid$(text, i, 1)",
    "            i = i + 1",
    "        End If",
    "    Loop",
    "End Function"]

func helperLines(module: string): seq[string] =
  let m = "\"" & module & "\""
  @[
    "Private Sub Fail(ByVal name As String, ByRef message As Variant)",
    "    Dim text As String",
    "    text = message",
    "    If Left$(text, Len(name) + 2) <> name & \": \" Then text = name & \": \" & text",
    "    message = Empty",
    "    Err.Raise 20003, " & m & ", text",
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
    "    Dim upper As Long",
    "    On Error Resume Next",
    "    upper = UBound(value, 2)",
    "    IsList = Err.Number <> 0",
    "End Function",
    "' Writes value at anchor: a scalar to that cell, a list as one row, a table as it is.",
    "Public Sub " & module & "_Put(ByVal anchor As Range, ByRef value As Variant)",
    "    Dim rows As Long, columns As Long",
    "    rows = 1",
    "    columns = 1",
    "    If IsArray(value) Then",
    "        If IsList(value) Then",
    "            columns = UBound(value) - LBound(value) + 1",
    "        Else",
    "            rows = UBound(value, 1) - LBound(value, 1) + 1",
    "            columns = UBound(value, 2) - LBound(value, 2) + 1",
    "        End If",
    "    End If",
    "    anchor.Resize(rows, columns).Value2 = value",
    "End Sub",
    "' Frees the DLL so that it can be rebuilt; the next call loads it again.",
    "Public Sub " & module & "_Unload()",
    "    Dim dll As LongPtr, i As Long",
    "    ready = False",
    "    For i = 1 To 1000",
    "        dll = GetModuleHandleW(StrPtr(\"" & dll & "\"))",
    "        If dll = 0 Then Exit Sub",
    "        If FreeLibrary(dll) = 0 Then Exit For",
    "    Next i",
    "    Err.Raise 20001, " & m & ", \"" & dll & " is still loaded. Close Excel to free it.\"",
    "End Sub",
    "Private Function SameTable(ByRef a As Variant, ByRef b As Variant) As Boolean",
    "    Dim i As Long, j As Long",
    "    If Not IsArray(b) Then Exit Function",
    "    If LBound(a, 1) <> LBound(b, 1) Or UBound(a, 1) <> UBound(b, 1) Then Exit Function",
    "    If LBound(a, 2) <> LBound(b, 2) Or UBound(a, 2) <> UBound(b, 2) Then Exit Function",
    "    For i = LBound(a, 1) To UBound(a, 1)",
    "        For j = LBound(a, 2) To UBound(a, 2)",
    "            If VarType(a(i, j)) <> VarType(b(i, j)) Then Exit Function",
    "            If a(i, j) <> b(i, j) Then Exit Function",
    "        Next j",
    "    Next i",
    "    SameTable = True",
    "End Function",
    "' Empty when text and a 2 x 3 table come back from the DLL as they went.",
    "Private Function EchoProblem() As String",
    "    Dim text As Variant, table(1 To 2, 1 To 3) As Variant, sent As Variant, back As Variant",
    "    On Error GoTo failed",
    "    text = \"J\" & ChrW$(246) & \"rg\"",
    "    If nvs_echo(text, back) <> 0 Then",
    "        EchoProblem = back",
    "        Exit Function",
    "    End If",
    "    If VarType(back) <> vbString Then",
    "        EchoProblem = \"text did not come back as text\"",
    "        Exit Function",
    "    End If",
    "    If StrComp(back, text, vbBinaryCompare) <> 0 Then",
    "        EchoProblem = \"text came back changed\"",
    "        Exit Function",
    "    End If",
    "    table(1, 1) = 1.5",
    "    table(1, 2) = text",
    "    table(1, 3) = True",
    "    table(2, 1) = -3#",
    "    table(2, 2) = Empty",
    "    table(2, 3) = \"\"",
    "    sent = table",
    "    back = Empty",
    "    If nvs_echo(sent, back) <> 0 Then",
    "        EchoProblem = back",
    "    ElseIf Not SameTable(sent, back) Then",
    "        EchoProblem = \"the table came back changed\"",
    "    End If",
    "    Exit Function",
    "failed:",
    "    EchoProblem = Err.Description",
    "End Function",
    "Public Sub " & module & "_SelfCheck()",
    "    Dim report(0 To 5) As String, failure As String, problem As String",
    "    Dim bits As String, bound As String, missing As String, about As Variant, dll As LongPtr",
    "#If Win64 Then",
    "    bits = \"64-bit\"",
    "#Else",
    "    bits = \"32-bit\"",
    "#End If",
    "    report(0) = \"" & module & " self-check: Excel \" & Application.Version & \" \" & bits & _",
    "        \"; workbook \" & ThisWorkbook.FullName",
    "    ready = False",
    "    On Error Resume Next",
    "    Bind",
    "    If Err.Number <> 0 Then failure = Err.Description",
    "    On Error GoTo 0",
    "    dll = GetModuleHandleW(StrPtr(\"" & dll & "\"))",
    "    If dll = 0 Then",
    "        report(1) = \"DLL    \" & nv_path & \" not loaded\"",
    "        report(2) = \"ABOUT  skipped\"",
    "        report(3) = \"BOUND  skipped\"",
    "        report(4) = \"ECHO   skipped\"",
    "    Else",
    "        report(1) = \"DLL    \" & nv_path & \" found, loaded\"",
    "        On Error Resume Next",
    "        If nvs_about(about) <> 0 Then problem = about",
    "        If Err.Number <> 0 Then problem = Err.Description",
    "        On Error GoTo 0",
    "        If Len(problem) = 0 Then",
    "            report(2) = \"ABOUT  " & dll & " \" & about",
    "        Else",
    "            report(2) = \"ABOUT  failed: \" & problem",
    "            If Len(failure) = 0 Then failure = problem",
    "        End If"]
  for e in exports:
    result.add "        If GetProcAddress(dll, \"" & e.symbol & "\") = 0 Then"
    result.add "            missing = missing & \" " & e.name & "\""
    result.add "        Else"
    result.add "            bound = bound & \" " & e.name & "\""
    result.add "        End If"
  result.add [
    "        If Len(missing) = 0 Then",
    "            report(3) = \"BOUND \" & bound",
    "        Else",
    "            report(3) = \"MISSING\" & missing",
    "            If Len(failure) = 0 Then failure = \"missing\" & missing",
    "        End If",
    "        problem = EchoProblem()",
    "        If Len(problem) = 0 Then",
    "            report(4) = \"ECHO   text and a 2 x 3 table went to the DLL and came back equal\"",
    "        Else",
    "            report(4) = \"ECHO   failed: \" & problem",
    "            If Len(failure) = 0 Then failure = problem",
    "        End If",
    "    End If",
    "    If Len(failure) = 0 Then",
    "        report(5) = \"RESULT ok\"",
    "    Else",
    "        report(5) = \"RESULT \" & failure",
    "    End If",
    "    Debug.Print Join(report, vbCrLf)",
    "    MsgBox Join(report, vbCrLf), vbInformation, \"" & module & " self-check\"",
    "End Sub"]

func renderBas*(name: string; exports: openArray[ExportInfo]; source = "";
    passResult = PassResultVariable): string {.raises: [ValueError].} =
  ## The text of the VBA module `<name>` for `<name>.dll`, ASCII with CRLF line ends.
  ## `source` is the Nim file named in the header, when given. A character of a doc comment
  ## outside ASCII is written as `?`. Raises `ValueError` for a line VBA cannot hold.
  let dll = name & ".dll"
  let origin = if source.len > 0: " from " & asciiLine(source) else: ""
  var lines = @[
    "Attribute VB_Name = \"" & name & "\"",
    "' Generated by nimvba " & NimvbaVersion & origin & " for " & dll &
      ". Do not edit: rebuild, then import again.",
    "Option Explicit",
    "Private Declare PtrSafe Function LoadLibraryW Lib \"kernel32\" (ByVal path As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetModuleHandleW Lib \"kernel32\" (ByVal name As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetProcAddress Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As String) As LongPtr",
    "Private Declare PtrSafe Function GetFileAttributesW Lib \"kernel32\" (ByVal path As LongPtr) As Long",
    "Private Declare PtrSafe Function GetModuleFileNameW Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As LongPtr, ByVal size As Long) As Long",
    "Private Declare PtrSafe Function FreeLibrary Lib \"kernel32\" (ByVal dll As LongPtr) As Long"]
  for e in exports:
    lines.add declareLines(e, dll)
  lines.add [
    "Private Declare PtrSafe Function nvs_about Lib \"" & dll & "\" Alias \"nimvba_about\" ( _",
    "    ByRef result As Variant) As Long",
    "Private Declare PtrSafe Function nvs_echo Lib \"" & dll & "\" Alias \"nimvba_echo\" ( _",
    "    ByRef value As Variant, ByRef result As Variant) As Long",
    "Private ready As Boolean",
    "Private nv_path As String"]
  for e in exports:
    lines.add wrapperLines(e, passResult)
  lines.add bindLines(name, exports)
  lines.add messageLines(name)
  lines.add oneDriveLines(name)
  lines.add helperLines(name)
  lines.add toolLines(name, exports)
  for line in lines:
    if line.len > MaxLineLen:
      raise newException(ValueError, "a generated VBA line is longer than " & $MaxLineLen &
        " characters: " & line.substr(0, 60))
  lines.join("\r\n") & "\r\n"

# ---------------------------------------------------------------------------
# Pure content builder (callable at any time, takes decls as argument)
# ---------------------------------------------------------------------------

func buildModuleContent*(dllName: string; decls: seq[string]): string =
  ## Render the full text of a VBA ``.bas`` module from *decls*.
  ## This func is pure so it can also be called directly in tests.
  var lines: seq[string]
  lines.add "Attribute VB_Name = \"NimBridge\""
  lines.add "'"
  lines.add "' Auto-generated by nimvba — DO NOT EDIT BY HAND"
  lines.add "' DLL: " & dllName
  lines.add "'"
  lines.add ""
  lines.add "Option Explicit"
  lines.add ""
  lines.add "' -- Initialisation ------------------------------------------"
  lines.add "Public Declare PtrSafe Sub nimvbaInit _"
  lines.add "    Lib \"" & dllName & "\" ()"
  lines.add ""
  lines.add "Public Declare PtrSafe Sub nimvbaDeinit _"
  lines.add "    Lib \"" & dllName & "\" ()"
  lines.add ""
  lines.add "' -- Exported procedures -------------------------------------"
  for decl in decls:
    lines.add ""
    lines.add decl
  lines.join("\n") & "\n"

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

proc renderManifest*(name: string; exports: openArray[ExportInfo]): string =
  ## The text of `<name>.json`: `dll`, `module`, the `nimvba` version and per export `name`,
  ## `symbol`, `form`, `doc`, `params` (`name`, `nim`, `vba`, `writeBack`, `default`: the VBA
  ## literal, "" for none), `result` (`nim`, `vba`; null for a Sub) and `vbaSignature`, the
  ## wrapper's first line unwrapped. Keys are in that order; the text is ASCII (other
  ## characters are `\uXXXX` escapes) with CRLF line ends.
  var list = newJArray()
  for e in exports:
    list.add manifestEntry(e)
  let root = %*{"dll": name & ".dll", "module": name, "nimvba": NimvbaVersion, "exports": list}
  asciiJson(root.pretty).replace("\n", "\r\n") & "\r\n"

# ---------------------------------------------------------------------------
# The compile-time hook of `{.vbaExport.}`
# ---------------------------------------------------------------------------

proc checkVbaExport*(procDef: NimNode; e: ExportInfo) {.compileTime.} =
  ## Refuses, at `procDef`'s line, a name the VBA module of this DLL cannot hold. The
  ## module is named after the output file; nothing is checked unless it is a library.
  if appType != "lib":
    return
  let module = querySetting(SingleValueSetting.outFile).splitFile.name
  var why = moduleNameProblem(module)
  if why.len == 0:
    why = exportNameProblem(e, module)
  if why.len > 0:
    error("{.vbaExport.} " & why, procDef)

# ---------------------------------------------------------------------------
# Compile-time wrapper — reads the file channel then writes the .bas file
# ---------------------------------------------------------------------------

template generateVbaModule*(filename: static[string]; dllName: static[string] = "") =
  ## Write a VBA ``.bas`` file.  Call once after all ``{.vbaExport.}`` procs.
  static:
    var effectiveDll = vbaModuleDllName
    if dllName.len > 0:
      effectiveDll = dllName
    let decls = readVbaDecls()
    let content = buildModuleContent(effectiveDll, decls)
    writeFile(filename, content)
