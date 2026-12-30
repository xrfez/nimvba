## nimvba/codegen — the files generated from the compile-time list of `nimvba/registry`.
##
## `renderBas` gives the whole text of the VBA module of a DLL: private `Declare`s of the
## stubs, one public `Function` or `Sub` per export, `<Name>_SelfCheck`, `<Name>_Unload`
## and the private helpers they share. Excel modules also provide `<Name>_Put`.
## For other VBA programs, `-d:nimvbaHost=other` adds `<Name>_Use` to set the DLL folder.
## Generated locals use the `nvl_` prefix, which an export or a parameter cannot start with.
## In Excel, the function of an export no cell may use refuses a call from a worksheet cell.
## A wrapper that gets error 453 from its Declare marks the module not ready, runs `Bind`
## and repeats that call once; a second 453 raises 20001.
## `renderManifest` gives the JSON manifest of the same list. Both are pure functions of their
## inputs, so they run at compile time and in tests.
##
## When a library is built, an export pragma writes `<Name>.bas` and `<Name>.json` beside the
## output file, named after it (`-o:out/MyLib.dll` gives `out/MyLib.bas` and
## `out/MyLib.json`), rewritten whole as each export is seen.

import std/[compilesettings, json, macros, os, sequtils, strutils, unicode]
import nimvba/[cell, hosts, registry, selfcheck, types, vbanames]

const
  NimvbaVersion* = "2.1.0" ## the version the generated files name

  WrapWidth = 100 # preferred length of a generated line
  MaxLineLen = 1023 # VBA's limit
  MaxContinuations = 24 # VBA's limit for one logical line

# ---------------------------------------------------------------------------
# Lines
# ---------------------------------------------------------------------------

func layout(
    head: string, items: openArray[string], tail: string, width: int, breakFirst: bool
): seq[string] =
  ## `head & items.join(", ") & tail` on lines of about `width` characters, continued
  ## with ` _`.
  let indent = repeat(' ', head.len - head.strip(trailing = false).len + 4)
  var line = head
  if breakFirst:
    result.add line & " _"
    line = indent
  for i, item in items:
    let piece =
      if i < items.high:
        item & ","
      else:
        item & tail
    if line.len + piece.len + 3 > width and line.strip.len > 0 and
        (i > 0 or not breakFirst):
      result.add line.strip(leading = false) & " _"
      line = indent
    if line.len > 0 and line[^1] notin {' ', '('}:
      line.add ' '
    line.add piece
  if items.len == 0:
    line.add tail
  result.add line

func statement(
    head: string, items: openArray[string], tail: string, breakFirst = false
): seq[string] {.raises: [ValueError].} =
  ## `layout` at `WrapWidth`, or with longer lines when VBA's continuation limit requires.
  for width in [WrapWidth, MaxLineLen]:
    result = layout(head, items, tail, width, breakFirst)
    if result.len - 1 <= MaxContinuations and result.allIt(it.len <= MaxLineLen):
      return
  raise newException(
    ValueError,
    "the VBA line starting '" & head & "' is too long: VBA allows " & $MaxLineLen &
      " characters on a line and " & $MaxContinuations & " continuations",
  )

func asciiLine(s: string): string =
  ## `s` for a VBA source line: one `?` for each character outside printable ASCII.
  for c in s:
    if c == '\t' or c in {' ' .. '~'}:
      result.add c
    elif (c.uint8 and 0xC0) != 0x80: # not a UTF-8 continuation byte
      result.add '?'

func commentLines(doc: string): seq[string] =
  ## `doc` as `'` lines, with tabs written as spaces. A line is cut to VBA's limit,
  ## and one that ends in ` _` gets a `.` so VBA does not continue it onto the next line.
  if doc.len == 0:
    return
  for docLine in doc.splitLines:
    var rest = asciiLine(docLine.replace('\t', ' ')).strip(leading = false)
    while true:
      var cut = rest
      if rest.len > MaxLineLen - 3:
        let space = rest.rfind(' ', 0, MaxLineLen - 3)
        cut = rest.substr(
          0,
          if space > 0:
            space - 1
          else:
            MaxLineLen - 4,
        )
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
  if e.resultShape in {vsScalar, vsText}:
    vbaType(e.resultKind)
  else:
    "Variant"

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

func declareLines(e: ExportInfo, dll: string): seq[string] {.raises: [ValueError].} =
  var params: seq[string]
  for p in e.params:
    params.add declParam(p)
  params.add "ByRef " & freeName("result") & " As Variant"
  statement(
    "Private Declare PtrSafe Function nv_" & e.name & " Lib \"" & dll & "\" Alias \"" &
      e.symbol & "\" (",
    params,
    ") As Long",
    breakFirst = true,
  )

func callArgs(e: ExportInfo, names: openArray[string], res: string): seq[string] =
  for i, p in e.params:
    if p.shape == vsText and not p.writeBack:
      result.add "StrPtr(" & names[i] & ")"
    else:
      result.add names[i]
  result.add res

func failCall(e: ExportInfo, res: string): string =
  "Fail \"" & e.name & "\", " & res

func guardedDeclare(
    indent, callee: string, args: openArray[string]
): seq[string] {.raises: [ValueError].} =
  ## The Declare call, and only that statement, under the 453 handler. `Resume` repeats
  ## this assignment; `Fail` and every other statement stay outside it.
  let status = freeName("c")
  result = @[indent & "On Error GoTo " & freeName("stale")]
  result.add statement(indent & status & " = " & callee & "(", args, ")")
  result.add indent & "On Error GoTo 0"

func handlerTail(kind, name: string): seq[string] =
  ## Leaves the procedure before the label, so a successful call does not enter it.
  let leaving = if kind == "Sub": "Exit Sub" else: "Exit Function"
  @[
    "    " & leaving,
    freeName("stale") & ":",
    "    nvs_Again " & freeName("n") & ", \"" & name & "\"",
    "    Resume",
  ]

func rangeRead(e: ExportInfo, p: ExportParam): string =
  "RangeValues(" & p.name & ", \"" & e.name & "\", \"" & p.name & "\")"

func variantHelper(e: ExportInfo): seq[string] {.raises: [ValueError].} =
  ## For two or more `Variant` parameters: a private function that replaces one object by
  ## its values at a time and calls itself, so no array argument is copied. The result
  ## parameter is `nvl_slot`, never a local, so it cannot hide the wrapper's `nvl_r`.
  const slot = "nvl_slot"
  var params, names: seq[string]
  for p in e.params:
    params.add (
      if p.isVariant: "ByRef " & p.name & " As Variant"
      else:
        "ByVal " & p.name & " As " & vbaType(p.kind)
    )
    names.add p.name
  params.add "ByRef " & slot & " As Variant"
  let self = "nvc_" & e.name
  let held = freeName("held")
  result = statement("Private Function " & self & "(", params, ") As Long")
  result.add "    Dim " & held & " As Variant"
  result.add "    Dim " & freeName("c") & " As Long, " & freeName("n") & " As Long"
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
  result.add guardedDeclare("    ", "nv_" & e.name, callArgs(e, names, slot))
  result.add "    " & self & " = " & freeName("c")
  result.add handlerTail("Function", e.name)
  result.add "End Function"

func refusalLines(e: ExportInfo, module: string): seq[string] =
  ## For a function no cell may use, its first statement: the module's usual error when the
  ## caller is a worksheet cell, before `Bind` and before any argument is read.
  if e.form == efFunction and not e.cell:
    result = @[
      "    If TypeName(Application.Caller) = \"Range\" Then",
      "        Err.Raise 20003, \"" & module & "\", \"" & e.name &
        " cannot be used in a cell: it is not marked vbaFormula\"",
      "    End If",
    ]

func wrapperLines(
    e: ExportInfo, module: string, spec: HostSpec
): seq[string] {.raises: [ValueError].} =
  var params, names: seq[string]
  for p in e.params:
    params.add wrapperParam(p)
    names.add p.name
  let kind = if e.form == efSub: "Sub" else: "Function"
  let tail =
    if e.form == efSub:
      ")"
    else:
      ") As " & resultType(e)
  result = commentLines(e.doc)
  result.add statement("Public " & kind & " " & e.name & "(", params, tail)
  var variants: seq[int] = @[]
  if spec.worksheet:
    result.add refusalLines(e, module)
    for i, p in e.params:
      if p.isVariant:
        variants.add i
  let reads = variants.filterIt(not e.params[it].writeBack)
  let res = freeName("r")
  let held = freeName("held")
  let status = freeName("c")
  let direct = not (reads.len > 0 and variants.len > 1)

  if reads.len == 1 and variants.len == 1:
    result.add "    Dim " & held & " As Variant"
  result.add "    Dim " & res & " As Variant"
  if direct:
    result.add "    Dim " & status & " As Long, " & freeName("n") & " As Long"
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
    result.add guardedDeclare("        ", "nv_" & e.name, callArgs(e, read, res))
    result.add "    Else"
    result.add guardedDeclare("        ", "nv_" & e.name, callArgs(e, names, res))
    result.add "    End If"
    result.add "    If " & status & " <> 0 Then " & failCall(e, res)
  elif reads.len > 0:
    var args = names
    args.add res
    result.add statement(
      "    If nvc_" & e.name & "(", args, ") <> 0 Then " & failCall(e, res)
    )
  else:
    result.add guardedDeclare("    ", "nv_" & e.name, callArgs(e, names, res))
    result.add "    If " & status & " <> 0 Then " & failCall(e, res)
  if e.form != efSub:
    result.add "    " & e.name & " = " & res
  if direct:
    result.add handlerTail(kind, e.name)
  result.add "End " & kind
  if reads.len > 0 and variants.len > 1:
    result.add variantHelper(e)

# ---------------------------------------------------------------------------
# The module
# ---------------------------------------------------------------------------

func bindLines(
    module: string, exports: openArray[ExportInfo], spec: HostSpec
): seq[string] =
  ## `Bind`: finds the DLL in the host folder, loads it, refuses another copy already
  ## bound to the bare DLL name and checks that every export resolves. The copy check
  ## compares module handles: the handle of the bare name before `LoadLibraryW`, and the
  ## handle that call returned. A path of 260 characters or more is an error, not a load.
  ## A refusal after the load gives that load back only if the file at this path was
  ## loaded before the call. So one load stays however many cells call, which keeps the
  ## Nim runtime from starting again on each call, and `<Name>_Unload`, which gives back
  ## at most 1,000 loads, can still free the file.
  ## `canHaveWebPath` false skips the web-address branch.
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  result = @[
    "Private Sub Bind()",
    "    Dim nvl_path As String, nvl_bound As LongPtr, nvl_dll As LongPtr, nvl_stale As String",
    "    Dim nvl_held As LongPtr",
    "    Dim nvl_bare As String",
    "    nvl_path = " & spec.folderExpr,
  ]
  if spec.canHaveWebPath:
    result.add [
      "    If LCase$(nvl_path) Like \"http://*\" Or LCase$(nvl_path) Like \"https://*\" Then",
      "        nvl_path = OneDriveDll(nvl_path)",
      "    Else",
      "        nvl_path = nvl_path & \"\\" & dll & "\"",
      "        If Not (nvl_path Like \"[A-Za-z]:\\*\" Or nvl_path Like \"\\\\*\") Then " &
        "Err.Raise 20001, " & m & ", LocationText(nvl_path)",
      "    End If",
    ]
  else:
    if spec.suppliedFolder:
      result.add "    If Right$(nvl_path, 1) <> \"\\\" Then nvl_path = nvl_path & \"\\\""
      result.add "    nvl_path = nvl_path & \"" & dll & "\""
    else:
      result.add "    nvl_path = nvl_path & \"\\" & dll & "\""
    result.add "    If Not (nvl_path Like \"[A-Za-z]:\\*\" Or nvl_path Like \"\\\\*\") Then " &
      "Err.Raise 20001, " & m & ", LocationText(nvl_path)"
  result.add [
    "    If Len(nvl_path) >= 260 Then Err.Raise 20001, " & m & ", TooLongText(nvl_path)",
    "    If GetFileAttributesW(StrPtr(nvl_path)) = -1 Then Err.Raise 20001, " & m &
      ", MissingText(nvl_path)",
    "    ' the file a bare Lib name is already bound to, if anything",
    "    nvl_bare = \"" & dll & "\"",
    "    nvl_bound = GetModuleHandleW(StrPtr(nvl_bare))",
    "    nvl_held = GetModuleHandleW(StrPtr(nvl_path))",
    "    nvl_dll = LoadLibraryW(StrPtr(nvl_path))",
    "    If nvl_dll = 0 Then Err.Raise 20001, " & m &
      ", LoadText(nvl_path, Err.LastDllError)",
    "    If nvl_bound <> 0 And nvl_bound <> nvl_dll Then",
    "        If nvl_held <> 0 Then FreeLibrary nvl_dll",
    "        Err.Raise 20001, " & m & ", OtherCopyText(nvl_bound)",
    "    End If",
  ]
  for e in exports:
    result.add "    If GetProcAddress(nvl_dll, \"" & e.symbol &
      "\") = 0 Then nvl_stale = nvl_stale & \", " & e.name & "\""
  result.add [
    "    If Len(nvl_stale) > 0 Then",
    "        If nvl_held <> 0 Then FreeLibrary nvl_dll",
    "        Err.Raise 20002, " & m & ", StaleText(Mid$(nvl_stale, 3))",
    "    End If",
    "    ready = True",
    "End Sub",
  ]

func messageLines(module: string, spec: HostSpec): seq[string] =
  ## The texts of `Bind`'s errors. `OtherCopyText` names the folder of the loaded copy.
  ## `TooLongText` names a path of 260 characters or more, with its length. When
  ## `fixedFile` is set, it says a shorter module name may help, and that a redirected
  ## or roaming APPDATA folder may be too long by itself. That file cannot be moved.
  ## For an author-supplied folder, name the setter even when no folder was set.
  let dll = module & ".dll"
  var advice, missing, tooLong: string
  if spec.suppliedFolder:
    advice = "call " & module & "_Use \"\"<folder>\"\" with a local drive or UNC folder"
    missing = "in the " & spec.fileNoun
    tooLong = "Move " & dll & " to a shorter folder and call " & module & "_Use again."
  else:
    advice =
      if spec.locationAdvice.len == 0:
        "save this " & spec.fileNoun & " beside it in a local folder"
      else:
        spec.locationAdvice
    missing = "beside this " & spec.fileNoun
    tooLong =
      if spec.fixedFile:
        "A shorter module name may help. A redirected or roaming " &
          "APPDATA folder may be too long by itself."
      else:
        "Move the " & spec.fileNoun & " and " & dll & " to a shorter folder."
  @[
    "Private Function LocationText(ByVal path As String) As String",
    "    LocationText = \"" & dll & " cannot be located: " & advice & " (\" & _",
    "        path & \").\"",
    "End Function",
    "Private Function MissingText(ByVal path As String) As String",
    "    MissingText = \"" & dll & " was not found " & missing & " (\" & path & _",
    "        \"). Copy it into that folder.\"",
    "End Function",
    "Private Function TooLongText(ByVal path As String) As String",
    "    TooLongText = path & \" is too long (\" & Len(path) & _",
    "        \" characters). " & tooLong & "\"",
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
    "    OtherCopyText = \"Another " & dll &
      " is already loaded from \" & nvl_folder & _",
    "        \". Close " & spec.program & ", or keep one copy.\"",
    "End Function",
    "Private Function StaleText(ByVal names As String) As String",
    "    Dim nvl_verb As String",
    "    nvl_verb = \"is\"",
    "    If InStr(names, \",\") > 0 Then nvl_verb = \"are\"",
    "    StaleText = \"" & module & ".bas does not match " & dll &
      " (\" & names & \" changed or \" & nvl_verb & _",
    "        \" missing). Import the " & module & ".bas built with this DLL.\"",
    "End Function",
  ]

func article(noun: string): string =
  ## The indefinite article for `noun`: "an" when it starts with a vowel, otherwise "a".
  if noun.len > 0 and noun[0] in {'A', 'E', 'I', 'O', 'U', 'a', 'e', 'i', 'o', 'u'}:
    "an"
  else:
    "a"

func oneDriveLines(module: string, spec: HostSpec): seq[string] =
  ## For a host file whose location is a web address, the DLL is looked for under each
  ## local OneDrive folder Windows names, at the longest tail of the address that exists.
  ## A candidate of 260 characters or more is an error; it is not skipped for a shorter one.
  ## Emitted only when `spec.canHaveWebPath`. The miss text uses "an" before a file noun
  ## that starts with a vowel.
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
    "                If Len(nvl_candidate) >= 260 Then Err.Raise 20001, " & m &
      ", TooLongText(nvl_candidate)",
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
    "            \" and \" & nvl_other & \") for this " & spec.fileNoun &
      " (\" & address & _",
    "            \"). Move the " & spec.fileNoun & " and " & dll &
      " to a folder outside OneDrive.\"",
    "    End If",
    "    If nvl_longest < 0 Then",
    "        Err.Raise 20001, " & m & ", \"" & dll & " could not be found for " &
      article(spec.fileNoun) & " " & spec.fileNoun & " opened from \" & _",
    "            \"OneDrive or SharePoint (\" & address & \"). Move the " & spec.fileNoun &
      " and " & dll & " \" & _",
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
    "End Function",
  ]

func againLines(module: string, spec: HostSpec): seq[string] =
  ## `nvs_Again`: error 453 from a Declare marks the module not ready, runs `Bind` and
  ## returns, so `Resume` repeats that call once. A second 453 raises 20001. When
  ## `fixedFile` or `suppliedFolder` is set, that text advises restarting the program. Otherwise it
  ## advises closing the program and opening the file again. Any other error is
  ## re-raised with its number, source and description. `Bind`'s own error leaves this
  ## procedure.
  let tries = freeName("tries")
  let called = freeName("proc")
  let dll = module & ".dll"
  let closing =
    if spec.fixedFile or spec.suppliedFolder:
      "Restart " & spec.program & "."
    else:
      "Close " & spec.program & " and open the " & spec.fileNoun & " again."
  let replaced =
    ": " & dll & " was replaced while " & spec.program &
    " ran and VBA still holds the old copy. " & closing
  @[
    "' Error 453 from a Declare: bind again and repeat that call once.",
    "Private Sub nvs_Again(ByRef " & tries & " As Long, ByVal " & called & " As String)",
    "    If Err.Number <> 453 Then Err.Raise Err.Number, Err.Source, Err.Description",
    "    If " & tries & " > 0 Then Err.Raise 20001, \"" & module & "\", " & called &
      " & \"" & replaced & "\"",
    "    " & tries & " = 1",
    "    ready = False",
    "    Bind",
    "End Sub",
  ]

func helperLines(module: string, spec: HostSpec): seq[string] =
  let m = "\"" & module & "\""
  result = @[
    "Private Sub Fail(ByVal name As String, ByRef message As Variant)",
    "    Dim nvl_text As String",
    "    nvl_text = message",
    "    If Left$(nvl_text, Len(name) + 2) <> name & \": \" Then nvl_text = name & \": \" & nvl_text",
    "    message = Empty",
    "    Err.Raise 20003, " & m & ", nvl_text",
    "End Sub",
  ]
  if spec.worksheet:
    result.add [
      "Private Function RangeValues(ByRef source As Variant, ByVal name As String, _",
      "    ByVal param As String) As Variant",
      "    If TypeName(source) <> \"Range\" Then",
      "        Err.Raise 20003, " & m &
        ", name & \": \" & param & \": a \" & TypeName(source) & _",
      "            \" is not a value or a Range\"",
      "    End If",
      "    If source.Areas.Count > 1 Then",
      "        Err.Raise 20003, " & m & ", name & \": \" & param & _",
      "            \": a Range with more than one area\"",
      "    End If",
      "    RangeValues = source.Value2",
      "End Function",
      "Private Sub NeedsVariable(ByVal name As String, ByVal param As String)",
      "    Err.Raise 20003, " & m & ", name & \": \" & param & _",
      "        \": is changed in place; pass a Variant variable, not a Range (v = Range(...).Value2)\"",
      "End Sub",
    ]

func putLines(module: string): seq[string] =
  ## `<module>_Put` and its list check.
  @[
    "Private Function IsList(ByRef value As Variant) As Boolean",
    "    Dim nvl_upper As Long",
    "    On Error Resume Next",
    "    Err.Clear",
    "    nvl_upper = UBound(value, 2)",
    "    IsList = Err.Number <> 0",
    "    On Error GoTo 0",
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
  ]

func useLines(module, variable: string): seq[string] =
  ## Trim one trailing backslash before storing or comparing, preserving drive roots.
  @[
    "Public Sub " & module & "_Use(ByVal folder As String)",
    "    If Right$(folder, 1) = \"\\\" And Not (folder Like \"[A-Za-z]:\\\") Then",
    "        folder = Left$(folder, Len(folder) - 1)",
    "    End If",
    "    If ready Then",
    "        If StrComp(folder, " & variable &
      ", vbTextCompare) <> 0 Then Err.Raise 20001, " & "\"" & module & "\", \"Call " &
      module & "_Unload before changing the folder for " & module & ".dll.\"",
    "    Else",
    "        " & variable & " = folder",
    "    End If",
    "End Sub",
  ]

func unloadLines(module: string, spec: HostSpec): seq[string] =
  let dll = module & ".dll"
  let m = "\"" & module & "\""
  @[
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
    "    Err.Raise 20001, " & m & ", \"" & dll & " is still loaded. Close " &
      spec.program & " to free it.\"",
    "End Sub",
  ]

func vbaText(s: string): string =
  ## `s` as an ASCII VBA expression: quoted runs, with `ChrW` for each UTF-16 unit that is
  ## not printable ASCII.
  var parts: seq[string]
  var run = ""
  for r in s.runes:
    let cp = int(r)
    if cp in 32 .. 126:
      if cp == ord('"'):
        run.add "\"\""
      else:
        run.add char(cp)
    else:
      if run.len > 0:
        parts.add "\"" & run & "\""
        run = ""
      if cp < 0x10000:
        parts.add "ChrW(" & $cp & ")"
      else:
        parts.add "ChrW(" & $(0xD800 + ((cp - 0x10000) shr 10)) & ")"
        parts.add "ChrW(" & $(0xDC00 + ((cp - 0x10000) and 0x3FF)) & ")"
  if run.len > 0 or parts.len == 0:
    parts.add "\"" & run & "\""
  parts.join(" & ")

func vbaLiteral(v: ProbeValue): string =
  ## The VBA expression whose Variant has the type and value of `v`.
  case v.kind
  of pkLong:
    "CLng(" & $int64(v.value.number) & ")"
  of pkLongLong:
    "CLngLng(" & $int64(v.value.number) & "#)"
  of pkDouble:
    $v.value.number
  of pkBoolean:
    (if v.value.boolean: "True" else: "False")
  of pkString:
    vbaText(v.value.text)
  of pkEmpty:
    "Empty"
  of pkError:
    "CVErr(" & $(v.value.errorCode and 0xFFFF) & ")"

func selfCheckLines*(
    module: string, probe = SelfCheckProbe
): seq[string] {.raises: [ValueError].} =
  ## `<module>_SelfCheck`: it builds the array `probe` describes and returns the text
  ## `nimvba_selfcheck` answers. The comparing is the DLL's. Its Declare call retries once
  ## on error 453.
  let name = module & "_SelfCheck"
  result = @[
    "' Passes fixed values to the DLL: ok and a version, or the first value that differs.",
    "Public Function " & name & "() As String",
    "    Dim nvl_table(1 To 2, 1 To 2) As Variant",
    "    Dim nvl_nested As Variant, nvl_probe As Variant, nvl_r As Variant",
    "    Dim " & freeName("c") & " As Long, " & freeName("n") & " As Long",
    "    If Not ready Then Bind",
  ]
  for r, row in probe.table:
    for c, v in row:
      result.add "    nvl_table(" & $(r + 1) & ", " & $(c + 1) & ") = " & vbaLiteral(v)
  result.add "    nvl_nested = nvl_table"
  var items = probe.values.mapIt(vbaLiteral(it))
  items.add "nvl_nested"
  result.add statement("    nvl_probe = Array(", items, ")")
  result.add guardedDeclare("    ", "nvs_selfcheck", ["nvl_probe", freeName("r")])
  result.add [
    "    If " & freeName("c") & " <> 0 Then Fail \"" & name & "\", nvl_r",
    "    " & name & " = nvl_r",
  ]
  result.add handlerTail("Function", name)
  result.add "End Function"

func stubParam(p: ExportParam): string =
  ## A 32-bit stub parameter: `Variant`, with `Optional` and the default kept.
  result = "ByRef " & p.name & " As Variant"
  if p.default.len > 0:
    result = "Optional " & result & " = " & p.default

func publicStub(
    module, kind, name: string, params: openArray[string], spec: HostSpec
): seq[string] {.raises: [ValueError].} =
  ## A public procedure 32-bit VBA can compile, whose only act is to raise 20001.
  let target =
    if spec.suppliedFolder:
      "a 64-bit version of " & spec.program
    else:
      "64-bit " & spec.program
  let tail = if kind == "Sub": ")" else: ") As Variant"
  result = statement("Public " & kind & " " & name & "(", params, tail)
  result.add "    Err.Raise 20001, \"" & module & "\", \"" & module &
    ".dll is a 64-bit library and needs " & target & " for Windows.\""
  result.add "End " & kind

func bitnessStubs(
    module: string, exports: openArray[ExportInfo], spec: HostSpec
): seq[string] {.raises: [ValueError].} =
  ## The `#Else` of `#If Win64`: the same public names, each only raising 20001.
  for e in exports:
    var params: seq[string]
    for p in e.params:
      params.add stubParam(p)
    let kind = if e.form == efSub: "Sub" else: "Function"
    result.add publicStub(module, kind, e.name, params, spec)
  result.add publicStub(module, "Function", module & "_SelfCheck", [], spec)
  if spec.worksheet:
    result.add publicStub(
      module,
      "Sub",
      module & "_Put",
      ["ByRef anchor As Variant", "ByRef value As Variant"],
      spec,
    )
  if spec.suppliedFolder:
    result.add publicStub(
      module, "Sub", module & "_Use", ["ByVal folder As Variant"], spec
    )
  result.add publicStub(module, "Sub", module & "_Unload", [], spec)

func singleLineAscii(s: string): bool =
  ## Whether `s` is nonempty printable ASCII without double quotes.
  s.len > 0 and s.allCharsInSet({' ' .. '~'} - {'"'})

func printableAscii(s: string): bool =
  ## Whether `s` is nonempty printable ASCII. A double quote is allowed.
  s.len > 0 and s.allCharsInSet({' ' .. '~'})

func moduleText(
    name: string, exports: openArray[ExportInfo], source: string, spec: HostSpec
): string {.raises: [ValueError].} =
  let dll = name & ".dll"
  let origin =
    if source.len > 0:
      " from " & asciiLine(source)
    else:
      ""
  let hostLabel = headerLabel(spec)
  var lines = @[
    "Attribute VB_Name = \"" & name & "\"",
    "' Generated by nimvba " & NimvbaVersion & origin & " for " & dll & hostLabel &
      ". Do not edit: remove the module, then import again.",
    "Option Explicit",
    "#If Win64 Then",
    "Private Declare PtrSafe Function LoadLibraryW Lib \"kernel32\" (ByVal path As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetModuleHandleW Lib \"kernel32\" (ByVal name As LongPtr) As LongPtr",
    "Private Declare PtrSafe Function GetProcAddress Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As String) As LongPtr",
    "Private Declare PtrSafe Function GetFileAttributesW Lib \"kernel32\" (ByVal path As LongPtr) As Long",
    "Private Declare PtrSafe Function GetModuleFileNameW Lib \"kernel32\" (ByVal dll As LongPtr, " &
      "ByVal name As LongPtr, ByVal size As Long) As Long",
    "Private Declare PtrSafe Function FreeLibrary Lib \"kernel32\" (ByVal dll As LongPtr) As Long",
  ]
  for e in exports:
    lines.add declareLines(e, dll)
  lines.add statement(
    "Private Declare PtrSafe Function nvs_selfcheck Lib \"" & dll &
      "\" Alias \"nimvba_selfcheck\" (",
    ["ByRef probe As Variant", "ByRef " & freeName("result") & " As Variant"],
    ") As Long",
    breakFirst = true,
  )
  lines.add "Private ready As Boolean"
  if spec.suppliedFolder:
    lines.add "Private " & spec.folderExpr & " As String"
    lines.add useLines(name, spec.folderExpr)
  for e in exports:
    lines.add wrapperLines(e, name, spec)
  lines.add bindLines(name, exports, spec)
  lines.add messageLines(name, spec)
  if spec.canHaveWebPath:
    lines.add oneDriveLines(name, spec)
  lines.add helperLines(name, spec)
  lines.add againLines(name, spec)
  if spec.worksheet:
    lines.add putLines(name)
  lines.add unloadLines(name, spec)
  lines.add selfCheckLines(name)
  lines.add "#Else"
  lines.add bitnessStubs(name, exports, spec)
  lines.add "#End If"
  for line in lines:
    if line.len > MaxLineLen:
      raise newException(
        ValueError,
        "a generated VBA line is longer than " & $MaxLineLen & " characters: " &
          line.substr(0, 60),
      )
  lines.join("\r\n") & "\r\n"

func renderBas*(
    name: string, exports: openArray[ExportInfo], spec: HostSpec, source = ""
): string {.raises: [ValueError].} =
  ## Renders the module `<name>` for the host `spec` describes, with ASCII and CRLF.
  ## `program` and `fileNoun` must be nonempty printable ASCII without double quotes.
  ## `folderExpr` is a VBA expression, never inside a string literal, so a double quote
  ## is allowed; it must still be nonempty printable ASCII. A nonempty `locationAdvice`
  ## follows the `program` rule, because that text is placed inside a string literal.
  ## Invalid text raises `ValueError` before a line is rendered. `canHaveWebPath` false
  ## omits the OneDrive lookup. `worksheet` false omits Range adaptation, worksheet
  ## helpers and the Excel header. `fixedFile` true uses the fixed-file too-long and
  ## restart texts. With `suppliedFolder`, `folderExpr` names the private variable set by
  ## `<name>_Use`. An export with that name raises `ValueError`.
  var why = ""
  if not singleLineAscii(spec.program):
    why = "host program is not single-line ASCII"
  elif not singleLineAscii(spec.fileNoun):
    why = "host fileNoun is not single-line ASCII"
  elif not printableAscii(spec.folderExpr):
    why = "host folderExpr is not single-line ASCII"
  elif spec.locationAdvice.len > 0 and not singleLineAscii(spec.locationAdvice):
    why = "host locationAdvice is not single-line ASCII"
  if why.len > 0:
    raise newException(ValueError, why)
  if spec.suppliedFolder:
    for e in exports:
      if strutils.cmpIgnoreCase(e.name, name & "_Use") == 0:
        raise newException(
          ValueError,
          "'" & e.name &
            "' is the name of a procedure the module generates; rename the proc",
        )
  result = moduleText(name, exports, source, spec)

func renderBas*(
    name: string, exports: openArray[ExportInfo], source = "", host = vhExcel
): string {.raises: [ValueError].} =
  ## Renders the module `<name>` for `<name>.dll` in the selected VBA host, with ASCII and CRLF.
  ## Excel adapts Range arguments and supplies worksheet helpers. The other hosts pass
  ## arguments directly. For `vhOther` call `<name>_Use "<folder>"` before the first
  ## call and `<name>_Unload` before changing a bound folder. The folder may end in one backslash.
  ## A host whose folder cannot be a web address gets no OneDrive lookup.
  ## `source` is the Nim file named in the header, when given. A character of a doc comment
  ## outside ASCII is written as `?`. Raises `ValueError` for a `_Use` name collision, a
  ## built-in spec that breaks the `HostSpec` text rule, or for a VBA line over the limit.
  ## Declares, helpers and the real procedures are under `#If Win64`. The `#Else` repeats
  ## every public name as a `Variant` stub that only raises 20001, so 32-bit VBA compiles.
  ## A wrapper's Declare call, and only that statement, retries once on error 453.
  renderBas(name, exports, spec(host), source)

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
    params.add %*{
      "name": p.name,
      "nim": validUtf8(p.nimType),
      "vba": (if p.isVariant: "Variant" else: vbaType(p.kind)),
      "writeBack": p.writeBack,
      "default": validUtf8(p.default),
    }
  var res = newJNull()
  if e.form != efSub:
    res = %*{"nim": validUtf8(e.resultNimType), "vba": resultType(e)}
  %*{
    "name": e.name,
    "symbol": e.symbol,
    "form": $e.form,
    "cell": e.cell,
    "doc": validUtf8(e.doc),
    "params": params,
    "result": res,
    "vbaSignature": vbaSignature(e),
  }

func renderManifest*(
    name: string, exports: openArray[ExportInfo], host = vhExcel
): string =
  ## The text of `<name>.json`: `dll`, `module`, `host`, the `nimvba` version and per export `name`,
  ## `symbol`, `form`, `cell` (whether an Excel cell may use it), `doc`, `params` (`name`, `nim`, `vba`, `writeBack`, `default`: the VBA
  ## literal, "" for none), `result` (`nim`, `vba`; null for a Sub) and `vbaSignature`, the
  ## wrapper's logical line: physical continuation lines joined with single spaces, not one
  ## physical `.bas` line. Keys are in that order; the text is ASCII (other
  ## characters are `\uXXXX` escapes) with CRLF line ends.
  var list = newJArray()
  for e in exports:
    list.add manifestEntry(e)
  let root = %*{
    "dll": name & ".dll",
    "module": name,
    "host": $host,
    "nimvba": NimvbaVersion,
    "exports": list,
  }
  asciiJson(root.pretty).replace("\n", "\r\n") & "\r\n"

# ---------------------------------------------------------------------------
# The compile-time hook of `{.vbaExport.}`
# ---------------------------------------------------------------------------

proc makeDir(dir: string, at: NimNode, pragma: string) {.compileTime.} =
  ## The compiler creates the output folder only when it links, after this module's files
  ## are written, and its VM has no `createDir`: the host's shell makes it.
  if dirExists(dir):
    return
  # The target's `hostOS` says nothing about this machine; its library path does.
  let windowsHost = querySetting(SingleValueSetting.libPath).substr(1, 1) == ":"
  let command =
    if windowsHost:
      "cmd /c mkdir " & quoteShellWindows(dir.replace('/', '\\'))
    else:
      "mkdir -p " & quoteShellPosix(dir)
  let (output, code) = gorgeEx(command)
  if code != 0:
    error(pragma & " could not create the output folder " & dir & ": " & output, at)

proc writeOut(path, text: string, at: NimNode, pragma: string) {.compileTime.} =
  ## A path that cannot be written is a compile error at `at`, naming the path and the
  ## reason. A POSIX host probes with the same open the write will do (`: > path`); a
  ## non-zero exit is that error, the shell's reason, or the exit code when the reason is
  ## empty. A Windows host keeps the directory check. `writeFile`'s `IOError` is not
  ## catchable in the compiler VM, so either check has to run before the write.
  # The target's `hostOS` says nothing about this machine; its library path does.
  let windowsHost = querySetting(SingleValueSetting.libPath).substr(1, 1) == ":"
  if windowsHost:
    if dirExists(path):
      error(pragma & " could not write " & path & ": Is a directory", at)
    else:
      writeFile(path, text)
  else:
    let (output, code) = gorgeEx(": > " & quoteShellPosix(path))
    if code != 0:
      var reason = output.strip(leading = false, trailing = true)
      if reason.len == 0:
        reason = "exit " & $code
      error(pragma & " could not write " & path & ": " & reason, at)
    else:
      writeFile(path, text)

const nimvbaHost {.strdefine.} = "excel"

proc writeVbaFiles*(procDef: NimNode, pragma = "{.vbaExport.}") {.compileTime.} =
  ## Called by an export pragma, named `pragma` in errors, once the proc is in the list. In a library build it refuses,
  ## at the proc's line, a name the VBA module cannot hold, then writes `<Name>.bas` and
  ## `<Name>.json`, `<Name>` being the output file's base name, with every export so far.
  ## With no output name (`nim check` without `-o`) only the rules on `<Name>` itself, and
  ## on names made from it, wait. Nothing is checked or written unless the output is a
  ## library, and `nim check` writes nothing. A path that cannot be written is a compile
  ## error at that same line. `-d:nimvbaHost` selects excel (default), word, access,
  ## powerpoint, outlook or other.
  if appType != "lib":
    return
  var host: VbaHost
  try:
    host = parseHost(nimvbaHost)
  except ValueError as e:
    error(pragma & " invalid nimvbaHost=" & e.msg, procDef)
  let module = querySetting(SingleValueSetting.outFile).splitFile.name
  let exports = vbaExports()
  var why =
    if module.len > 0:
      moduleNameProblem(module, host, exports)
    else:
      ""
  if why.len == 0:
    why = exportNameProblem(exports[^1], module)
  if why.len > 0:
    error(pragma & " " & why, procDef)
  var bas, manifest = ""
  try:
    bas = renderBas(
      module,
      exports,
      querySetting(SingleValueSetting.projectFull).extractFilename,
      host,
    )
    manifest = renderManifest(module, exports, host)
  except ValueError as e:
    error(pragma & " " & e.msg, procDef)
  let dir = querySetting(SingleValueSetting.outDir)
  makeDir(dir, procDef, pragma)
  writeOut(dir & "/" & module & ".bas", bas, procDef, pragma)
  writeOut(dir & "/" & module & ".json", manifest, procDef, pragma)
