## nimvbacheck: checks a nimvba DLL without Excel. A 64-bit Windows console program; on
## Linux it runs under Wine.
##
##   nimvbacheck <dll> [--manifest FILE] [--timeout SECONDS] [--bas FILE [--usage FILE]]
##   nimvbacheck <dll> [--manifest FILE] [--timeout SECONDS] call <export>
##     ['<JSON array>'|@<file>]
##
## `<dll>` must be a 64-bit (x64, PE32+) DLL: the headers are read before any load, so a
## 32-bit or non-PE file is a failure in words. The manifest is `<Name>.json` beside the DLL
## unless `--manifest` names another. The DLL is loaded and every manifest `symbol` looked
## up with `GetProcAddress`; each export is reported `ok` or `missing` (a forwarded symbol
## is `ok`: a VBA `Declare` follows it too), with the manifest's `cell` (whether a worksheet
## cell may use it). Every export entry must have the boolean `cell`; a manifest without it
## is malformed, exactly as one whose `cell` is not true or false.
##
## `--bas FILE` checks the generated VBA module: it is ASCII, has CRLF line ends and lines
## under 1,024 characters, its `Attribute VB_Name` is the DLL's base name, every `Alias`
## of a `Declare` from this DLL is a symbol of the DLL and of the manifest (a stale alias is
## reported with its export's name and line), and every manifest export has a `Declare`.
## An alias starting `nimvba_` is the library's own support symbol: it must be in the DLL,
## need not be in the manifest, and its `Declare` is not checked further.
## Each such `Declare`'s parameters are checked against the manifest: count, order,
## `ByVal`/`ByRef` and type, then a trailing `ByRef ... As Variant` for the result, under
## any name, and `As Long`. Text is `ByVal ... As LongPtr`; a Boolean is
## `As Long`; a Variant is `ByRef`.
## Each `Public` wrapper, continuations joined with single spaces, is checked against
## `vbaSignature`, and its result type against `result` when that field is present. A
## function in Excel with `"cell": false` must first refuse a call from a worksheet cell, and no
## other procedure may refuse one. The required manifest `host` (excel, word, access,
## powerpoint, outlook or other) must match the module header.
##
## `--usage FILE` (with `--bas`) checks a hand-written module that calls the generated one:
## every call to a procedure the generated module declares `Public` passes an argument count
## its signature allows (`Optional` parameters counted); of a name declared twice, under
## `#If Win64` and `#Else`, the first signature. A `name:=` argument is matched by
## name: an unknown name, a name given twice, a required parameter left out, and a positional
## argument after a named one are each reported with the line. A call inside `Dim` or
## `ReDim` bounds is checked too. So is every `<Module>.<name>` call, and every bare call to
## a name that looks like one of the library's (`<Module>_...`, or an export of the
## manifest), that the module does not declare. A name used as VBA's own syntax is not a
## call, nor is a one-argument `Error` statement (`calls` in `nimvbacheck/vbamodule`).
## The scan is not a VBA parser: it handles line continuations, comments, string literals
## and `:`-separated statements, but cannot see calls in `With` blocks or late-bound calls
## (see `nimvbacheck/vbamodule` for the full list).
##
## `call` converts the arguments by the manifest's parameter types (see
## `nimvbacheck/variantjson`). A missing trailing argument takes the parameter's `default`,
## the VBA literal the generator writes (`""` for none, `2`, `0.5`, `True`/`False`,
## `"text"` with doubled quotes). `""` is required and is refused before the DLL is loaded.
## `@<file>` reads that array from a file. The file and the command-line JSON are refused,
## exit 2, before any call, when a byte is not valid UTF-8 (RFC 3629); the message names
## that byte's offset. Wine mangles non-ASCII arguments unless the locale is UTF-8, and a
## long array may not fit on the command line. A lone surrogate escape is refused:
## `"\ud800"` as not JSON (exit 2), `"\udc00"` as not valid UTF-8 (exit 1). Loading a DLL runs
## its start code: check only a DLL you trust. `call` calls the stub through `DispCallFunc`
## with a `VARIANT *result`
## and prints `{"status": 0, "result": ...}` (with `"writeBack": {<param>: ...}` for each
## write-back parameter, always a Variant: the manifest is refused otherwise) or
## `{"status": 2, "error": "greet: name is empty"}`. A wrong argument count or kind is
## refused before the DLL is loaded. A status-0 result whose Variant type is
## not the one the manifest's `result` names (Empty for `null`, any for a Variant) is an
## error with both types, exit 1. A Nim exception in the tool, including a defect, is one
## JSON object and exit 2. Every Variant and string the tool made is freed
## before it exits.
##
## Every command runs in a child process of the tool (`nimvbacheck/child`): the process that
## prints never loads the DLL. The child starts suspended, is assigned to a job with
## `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`, then resumes, so the parent's death ends the child
## and its temporary files. A child that ends without its object (a crash anywhere, `quit`,
## `TerminateProcess`) is `{"status":"crash","error":"the DLL ended the process before a
## result: exit code 1"}`, exit 1; one that ends with a code above 2 after its object adds
## that object as `finished`. A child that takes longer than `--timeout SECONDS` (default 60)
## is stopped: `{"status":"crash","error":"no result within 60 s: the command was stopped"}`.
## Text the child printed (the DLL's own `echo`, Nim's SIGSEGV message) is not passed on: the
## object holds its first 2,000 bytes as `output`, with `?` for each byte that is not
## part of valid UTF-8 (RFC 3629). Windows is asked to show no error dialog
## for the child. A start that fails with error 1359 is tried at most three times in all,
## with 400 ms between tries, because Wine's CreateProcessW returns that while the previous
## tool process's job is still being torn down; any other error is reported at once.
## `--child` is the tool's own option for that child: typed by hand it is refused.
##
## Output: one JSON object on standard output: the call's, or `{"ok": true, ...}` or
## `{"ok": false, "errors": [...]}`, where each error has `file`, `message` and, when they
## apply, `export` and `line`. Exit code 0: all good; 1: a check failed, the call returned
## a status, or the DLL crashed or was stopped; 2: a usage error, a file that cannot be
## read, or a Nim exception in the tool.

import std/[json, options, os, sequtils, strutils, widestrs]
import winim/inc/[objbase, windef, winbase, winerror]
import nimvbacheck/[child, manifest, pe, utf8, variantjson, vbamodule]

const
  defaultSeconds = 60 ## the `--timeout` default
  maxSeconds = 1000000 ## the largest `--timeout`
  supportPrefix = "nimvba_" ## the library's own symbols: in the DLL, not in the manifest
  usageText =
    "usage: nimvbacheck <dll> [--manifest FILE] [--bas FILE [--usage FILE]] " &
    "[--timeout SECONDS] [call <export> ['<JSON array>'|@<file>]]. Non-ASCII on the " &
    "command line needs a UTF-8 locale under Wine, or pass the arguments as @<file>. " &
    "Loading a DLL runs its start code: check only a DLL you trust. The tool needs Windows 8 " &
    "or later (or Wine) and must be allowed to put its child in a job; where it cannot, " &
    "every command answers with one JSON object saying so ('nimvbacheck could not start " &
    "its child process: error <number>, <Windows' text>') and exit 2."

type
  Exit = enum
    exitOk = 0 ## all good
    exitFailed = 1 ## a check failed
    exitUsage = 2 ## a usage error or a file that cannot be read

  UsageError = object of CatchableError
    ## A command line this tool does not take, or a file it cannot read: exit 2.
    file: string ## the file it could not read, "" for the command line

  Command = object
    dll, manifest, bas, usage: string
    call: bool ## `call`: the other fields below apply
    exportName: string
    args: JsonNode ## the call's arguments, a JSON array
    timeout: int ## seconds the child may take

  Frame = object
    ## The arguments of one stub call; every Variant in it is the tool's and is cleared.
    types: seq[VARTYPE] ## how `DispCallFunc` passes each of `args`
    args: seq[VARIANT] ## the arguments, the reference to `res` last
    values: seq[VARIANT] ## the Variant each `VARIANT *` parameter points at
    res: VARIANT

  Run = object ## What one command found: printed as one JSON object at the end.
    output: JsonNode
    errors: seq[JsonNode]

proc fail(r: var Run, file, message: string, exportName = "", line = 0) =
  ## Records a failed check; `message` is a whole sentence that names the file.
  let f = %*{"message": message}
  if file.len > 0:
    f["file"] = %file
  if exportName.len > 0:
    f["export"] = %exportName
  if line > 0:
    f["line"] = %line
  r.errors.add f

proc usage(message: string) {.noreturn.} =
  raise (ref UsageError)(msg: message & "; " & usageText)

proc unreadable(path, message: string) {.noreturn.} =
  raise (ref UsageError)(msg: message, file: path)

proc argumentText(arg: string): string

proc seconds(text: string): int =
  ## The `--timeout` value: a whole number of seconds from 1 to `maxSeconds`.
  try:
    result = parseInt(text)
  except ValueError:
    result = 0
  if result notin 1 .. maxSeconds:
    usage(
      "--timeout takes a whole number of seconds from 1 to " & $maxSeconds & ", not " &
        text
    )

proc parseCommand(params: seq[string]): Command =
  result = Command(timeout: defaultSeconds)
  var i = 0
  proc missingValue(option: string) {.noreturn.} =
    usage(
      option & (
        if option == "--timeout": " needs a number of seconds" else: " needs a file name"
      )
    )

  proc value(i: var int, option: string): string =
    inc i
    if i >= params.len:
      missingValue(option)
    params[i]

  var positional: seq[string]
  while i < params.len:
    let p = params[i]
    if p.startsWith("-"):
      # --name FILE, --name=FILE or --name:FILE
      let cut = p.find({'=', ':'})
      let key =
        if cut < 0:
          p
        else:
          p[0 ..< cut]
      if key notin ["--manifest", "--bas", "--usage", "--timeout"]:
        usage("unknown option " & p)
      let file =
        if cut < 0:
          value(i, key)
        else:
          p[cut + 1 .. ^1]
      if file.len == 0:
        missingValue(key)
      case key
      of "--manifest":
        result.manifest = file
      of "--bas":
        result.bas = file
      of "--usage":
        result.usage = file
      else:
        result.timeout = seconds(file)
    else:
      positional.add p
    inc i
  if positional.len == 0:
    usage("no DLL given")
  result.dll = positional[0]
  if positional.len > 1:
    if positional[1] != "call":
      usage("unexpected argument " & positional[1])
    if positional.len < 3:
      usage("call needs an export name")
    if positional.len > 4:
      usage("unexpected argument " & positional[4])
    result.call = true
    result.exportName = positional[2]
    let text = argumentText(
      if positional.len == 4:
        positional[3]
      else:
        "[]"
    )
    try:
      result.args = parseJson(text)
    except JsonParsingError, ValueError:
      usage("the arguments are not JSON (" & getCurrentExceptionMsg() & "): " & text)
    if result.args.kind != JArray:
      usage("the arguments are not a JSON array: " & text)
  if result.call and (result.bas.len > 0 or result.usage.len > 0):
    usage("call takes no --bas or --usage")
  if result.usage.len > 0 and result.bas.len == 0:
    usage("--usage needs --bas, the generated module it calls")
  if result.manifest.len == 0:
    result.manifest = result.dll.changeFileExt("json")

proc readText(path, what: string): string =
  try:
    readFile(path)
  except IOError, OSError:
    unreadable(
      path,
      path & ": cannot read the " & what & " (" & getCurrentExceptionMsg().strip & ")",
    )

proc argumentText(arg: string): string =
  ## The JSON array: `arg` itself, or the file named by a leading `@`.
  ## Either is refused, before it is parsed, when a byte is not RFC 3629 UTF-8.
  proc refuse(where, text: string) =
    let at = invalidUtf8At(text)
    if at >= 0:
      usage(where & " is not valid UTF-8 at byte " & $at)

  if arg.len > 0 and arg[0] == '@':
    if arg.len == 1:
      usage("@ needs a file name")
    let path = arg[1 .. ^1]
    result = readText(path, "arguments")
    refuse(path, result)
  else:
    refuse("the arguments", arg)
    result = arg

proc readManifest(path: string): Manifest =
  try:
    parseManifest(readText(path, "manifest"), path)
  except ManifestError as e:
    unreadable(path, e.msg)

proc loadDll(r: var Run, c: Command): HMODULE =
  ## Checks the headers, then loads the DLL; 0 when a check failed.
  let problem = dllProblem(readText(c.dll, "DLL"))
  if problem.isSome:
    r.fail(c.dll, c.dll & " is " & problem.get)
    return 0
  let path = newWideCString(absolutePath(c.dll))
  result =
    LoadLibraryExW(cast[LPCWSTR](toWideCString(path)), 0, LOAD_WITH_ALTERED_SEARCH_PATH)
  if result == 0:
    let code = GetLastError()
    r.fail(
      c.dll,
      c.dll & " did not load: error " & $code & ", " &
        osErrorMsg(OSErrorCode(code)).strip,
    )

proc hasSymbol(dll: HMODULE, symbol: string): bool =
  GetProcAddress(dll, cast[LPCSTR](symbol.cstring)) != nil

proc checkExports(r: var Run, dll: HMODULE, c: Command, m: Manifest) =
  ## Every manifest symbol is exported by the DLL.
  var list = newJArray()
  for e in m.exports:
    let found = hasSymbol(dll, e.symbol)
    let entry = %*{
      "name": e.name,
      "symbol": e.symbol,
      "status": if found: "ok" else: "missing",
      "cell": e.cell,
    }
    list.add entry
    if not found:
      r.fail(
        c.dll,
        c.dll & " has no symbol " & e.symbol & " for export " & e.name & " listed in " &
          m.path & ": rebuild the DLL, or the manifest is not this DLL's",
        e.name,
      )
  r.output["exports"] = list

func exportOf(symbol: string): string =
  ## The export a stub symbol `<name>_<hash8>` belongs to; `symbol` itself otherwise.
  let cut = symbol.rfind('_')
  if cut > 0 and symbol.len - cut == 9 and
      allCharsInSet(symbol[cut + 1 .. ^1], HexDigits):
    symbol[0 ..< cut]
  else:
    symbol

func passed(byVal: bool, name, typ: string): string =
  ## `ByVal name As Type` or `ByRef name As Type`.
  (if byVal: "ByVal " else: "ByRef ") & name & " As " & typ

func allowed(s: Signature): string =
  ## "2", "4 to 5", "at least 1".
  if s.maxArgs < 0:
    "at least " & $s.minArgs
  elif s.minArgs == s.maxArgs:
    $s.minArgs
  else:
    $s.minArgs & " to " & $s.maxArgs

proc checkNamed(
    r: var Run, c: Command, call: Call, sig: Signature, at, written: string
) =
  ## `name:=` arguments against the signature. A purely positional call is left to the count.
  var anyNamed = false
  for n in call.argNames:
    if n.len > 0:
      anyNamed = true
  if not anyNamed:
    return
  var seen = newSeq[bool](sig.params.len)
  var named = false
  var positional = 0
  for name in call.argNames:
    if name.len == 0:
      if named:
        r.fail(
          c.usage,
          at & written & " passes a positional argument after a named one",
          call.name,
          call.line,
        )
      elif positional < sig.params.len:
        if seen[positional]:
          r.fail(
            c.usage,
            at & written & " gives parameter " & sig.params[positional].name & " twice",
            call.name,
            call.line,
          )
        seen[positional] = true
        inc positional
    else:
      named = true
      var k = -1
      for j, p in sig.params:
        if cmpIgnoreCase(p.name, name) == 0:
          k = j
      if k < 0:
        r.fail(
          c.usage, at & written & " has no parameter " & name, call.name, call.line
        )
      elif seen[k]:
        r.fail(
          c.usage,
          at & written & " gives parameter " & sig.params[k].name & " twice",
          call.name,
          call.line,
        )
      else:
        seen[k] = true
  for j, p in sig.params:
    if not seen[j] and not p.optional:
      r.fail(
        c.usage, at & written & " leaves out parameter " & p.name, call.name, call.line
      )

proc checkUsage(r: var Run, c: Command, m: Manifest, bas, module: string) =
  ## Every call in the hand-written module to the generated one is declared there and
  ## passes an argument count its signature allows. Named arguments are matched by name.
  let text = readText(c.usage, "usage module")
  let procs = publicProcs(bas)
  var watched: seq[string]
  for p in procs:
    watched.add p.name
  for e in m.exports:
    watched.add e.name
  let found = calls(text, module, watched)
  for call in found:
    var k = -1
    for i, p in procs:
      if cmpIgnoreCase(p.name, call.name) == 0:
        k = i
        break # a generated module's `#Else` stubs come second
    let written = (if call.qualified: module & "." else: "") & call.name
    let at = c.usage & " line " & $call.line & ": "
    if k < 0:
      var message = at & written & " is not declared in " & c.bas
      if m.find(call.name) >= 0:
        message.add "; " & m.path & " lists export " & call.name &
          ": import the generated " & c.dll.splitFile.name & ".bas again"
      r.fail(c.usage, message, call.name, call.line)
    elif call.args < procs[k].minArgs or
        (procs[k].maxArgs >= 0 and call.args > procs[k].maxArgs):
      r.fail(
        c.usage,
        at & written & " is called with " & $call.args & " argument" &
          (if call.args == 1: "" else: "s") & "; " & c.bas & " line " & $procs[k].line &
          " declares it with " & allowed(procs[k]) & ": " & procs[k].text,
        call.name,
        call.line,
      )
    if k >= 0:
      r.checkNamed(c, call, procs[k], at, written)
  r.output["usage"] = %*{"file": c.usage, "calls": found.len}

proc checkStub(r: var Run, c: Command, e: Export, d: Declare) =
  ## The stub `Declare` matches the parameters the manifest derives, plus the trailing
  ## result slot and `As Long`.
  let expected = stubParams(e)
  let at = c.bas & " line " & $d.line & ": Declare for export " & e.name
  let n = min(d.params.len, expected.len)
  for i in 0 ..< n:
    let got = d.params[i]
    let exp = expected[i]
    let named = i < e.params.len # the result slot may have any name
    if got.byVal != exp.byVal or (named and cmpIgnoreCase(got.name, exp.name) != 0) or
        cmpIgnoreCase(got.typ, exp.typ) != 0:
      r.fail(
        c.bas,
        at & " parameter " & exp.name & ": expected " &
          passed(exp.byVal, exp.name, exp.typ) & ", got " &
          passed(got.byVal, got.name, got.typ),
        e.name,
        d.line,
      )
  if d.params.len < expected.len:
    for i in d.params.len ..< expected.len:
      let p = expected[i]
      r.fail(
        c.bas,
        at & " parameter " & p.name & ": expected " & passed(p.byVal, p.name, p.typ) &
          ", the Declare has no such parameter",
        e.name,
        d.line,
      )
  elif d.params.len > expected.len:
    for i in expected.len ..< d.params.len:
      let p = d.params[i]
      r.fail(
        c.bas,
        at & " parameter " & p.name & ": expected no such parameter, got " &
          passed(p.byVal, p.name, p.typ),
        e.name,
        d.line,
      )
  if cmpIgnoreCase(d.returns, "Long") != 0:
    let got =
      if d.returns.len == 0:
        "no return type"
      else:
        "As " & d.returns
    r.fail(c.bas, at & ": expected As Long, got " & got, e.name, d.line)

proc checkWrappers(r: var Run, c: Command, m: Manifest, data: string) =
  ## Each export's `Public` wrapper matches `vbaSignature`, its result type matches
  ## `result` when that field is present, and its cell refusal follows the host and `cell`.
  let procs = publicProcs(data)
  for e in m.exports:
    var k = -1
    for i, p in procs:
      if cmpIgnoreCase(p.name, e.name) == 0:
        k = i
        break
    let expected = e.vbaSignature.splitWhitespace.join(" ")
    if k < 0:
      r.fail(
        c.bas,
        c.bas & ": export " & e.name & " has no Public " & e.form & "; expected " &
          (if expected.len > 0: expected else: "a vbaSignature"),
        e.name,
      )
      continue
    let got = procs[k].text
    let at = c.bas & " line " & $procs[k].line & ": export " & e.name
    if expected.len == 0:
      r.fail(
        c.bas,
        at & " has no vbaSignature in " & m.path & " to compare with \"" & got & "\"",
        e.name,
        procs[k].line,
      )
    elif got != expected:
      r.fail(
        c.bas,
        at & " wrapper is \"" & got & "\"; expected \"" & expected & "\" (vbaSignature)",
        e.name,
        procs[k].line,
      )
    for problem in refusalProblems(
      data, procs[k].line, e.name, m.host, e.form == "function" and not e.cell
    ):
      r.fail(c.bas, at & problem, e.name, procs[k].line)
    if e.resultSeen:
      let gotType = signatureResult(got)
      let expType = if e.hasResult: e.resultVba else: ""
      if cmpIgnoreCase(gotType, expType) != 0:
        r.fail(
          c.bas,
          at & " result type is " & (if gotType.len == 0: "nothing" else: gotType) &
            "; expected " & (if expType.len == 0: "nothing" else: expType),
          e.name,
          procs[k].line,
        )

proc checkModule(r: var Run, dll: HMODULE, c: Command, m: Manifest) =
  ## The generated module's file rules, name, `Declare` aliases, stub shape and wrappers.
  let data = readText(c.bas, "VBA module")
  for p in formatProblems(data, c.bas, m.host):
    r.fail(c.bas, p.message, line = p.line)
  let base = c.dll.splitFile.name
  let dllName = c.dll.extractFilename
  let name = moduleName(data)
  if name.isNone:
    r.fail(
      c.bas,
      c.bas & " has no Attribute VB_Name line; expected Attribute VB_Name = \"" & base &
        "\"",
    )
  elif name.get[0] != base:
    r.fail(
      c.bas,
      c.bas & " is module \"" & name.get[0] & "\" (Attribute VB_Name, line " &
        $name.get[1] & "); expected \"" & base & "\", the DLL's base name",
      line = name.get[1],
    )
  var declared: seq[string]
  for d in declares(data):
    if cmpIgnoreCase(d.lib, dllName) == 0 or cmpIgnoreCase(d.lib, base) == 0:
      let symbol = if d.alias.len > 0: d.alias else: d.name
      declared.add symbol
      let inDll = hasSymbol(dll, symbol)
      let support = symbol.startsWith(supportPrefix)
      let symbolIndex =
        if support:
          -1
        else:
          m.findSymbol(symbol)
      let inManifest = symbolIndex >= 0
      if support:
        if not inDll:
          r.fail(
            c.bas,
            c.bas & " line " & $d.line & ": Alias \"" & symbol &
              "\" is a support symbol of the nimvba library and is not in " & dllName,
            line = d.line,
          )
      elif not (inDll and inManifest):
        let exportName = exportOf(symbol)
        var message =
          c.bas & " line " & $d.line & ": Alias \"" & symbol & "\" (export " & exportName &
          ") is " & (
            if not (inDll or inManifest): "in neither " & dllName & " nor " & m.path
            elif inDll: "in " & dllName & " but not in " & m.path
            else: "in " & m.path & " but not in " & dllName
          )
        let k = m.find(exportName)
        if k >= 0 and m.exports[k].symbol != symbol:
          message.add "; it lists " & exportName & " as " & m.exports[k].symbol &
            ": the module is stale, import the generated " & base & ".bas again"
        r.fail(c.bas, message, exportName, d.line)
      if inManifest:
        checkStub(r, c, m.exports[symbolIndex], d)
  for e in m.exports:
    if e.symbol notin declared:
      r.fail(
        c.bas,
        c.bas & " declares no stub for export " & e.name & " (" & e.symbol & " in " &
          m.path & "): import the generated " & base & ".bas again",
        e.name,
      )
  checkWrappers(r, c, m, data)
  r.output["bas"] = %*{
    "file": c.bas,
    "module": (if name.isSome: name.get[0] else: ""),
    "aliases": declared.len,
  }
  if c.usage.len > 0:
    checkUsage(
      r,
      c,
      m,
      data,
      if name.isSome:
        name.get[0]
      else:
        base,
    )

func countText(e: Export): string =
  ## "takes 2 arguments (a, b)", "takes 4 to 5 arguments (...)", "takes no arguments".
  let required = e.requiredParams
  if e.params.len == 0:
    return "takes no arguments"
  result =
    "takes " & (if required < e.params.len: $required & " to "
    else: "") & $e.params.len &
    (if e.params.len == 1: " argument (" else: " arguments (")
  for i, p in e.params:
    result.add (if i > 0: ", " else: "") & p.name
  result.add ")"

proc prepare(f: var Frame, e: Export, args: JsonNode) =
  ## Converts the arguments; raises `ArgumentError` for a wrong count or kind. What it made
  ## before a refusal stays in `f` to be cleared.
  if args.len < e.requiredParams or args.len > e.params.len:
    raise
      newException(ArgumentError, e.name & " " & countText(e) & ", got " & $args.len)
  let n = e.params.len
  f.types = newSeq[VARTYPE](n + 1)
  f.args = newSeq[VARIANT](n + 1)
  f.values = newSeq[VARIANT](n)
  for i, p in e.params:
    let where = e.name & " argument " & $(i + 1) & " (" & p.name & ")"
    let j =
      if i < args.len:
        args[i]
      else:
        vbaLiteral(p.default, where)
    if p.kind == akVariant:
      toVariant(j, f.values[i], where)
      f.types[i] = VT_BYREF or VT_VARIANT
      f.args[i].pvarVal = addr f.values[i]
      f.args[i].vt = f.types[i]
    else:
      f.types[i] = toArg(j, p.kind, f.args[i], where)
  f.types[n] = VT_BYREF or VT_VARIANT
  f.args[n].pvarVal = addr f.res
  f.args[n].vt = f.types[n]

proc clear(f: var Frame) =
  ## Frees every string and array the tool or the stub left in `f`.
  for v in f.args.mitems:
    discard VariantClear(addr v)
  for v in f.values.mitems:
    discard VariantClear(addr v)
  discard VariantClear(addr f.res)

func resultProblem(e: Export, vt: VARTYPE): string =
  ## "" when a status-0 result of Variant type `vt` is what the manifest's `result` declares:
  ## Empty for `null`, the Variant type of a scalar it names, anything for a Variant. The
  ## manifest without `result` is not checked.
  const kinds = [
    ("Integer", VT_I2),
    ("Long", VT_I4),
    ("LongLong", VT_I8),
    ("Byte", VT_UI1),
    ("Single", VT_R4),
    ("Double", VT_R8),
    ("Boolean", VT_BOOL),
    ("String", VT_BSTR),
  ]
  if e.resultSeen and not e.hasResult and vt != VT_EMPTY:
    return "Variant type " & $vt & "; expected Empty (0), as \"result\" is null"
  if e.hasResult:
    for (name, kind) in kinds:
      if cmpIgnoreCase(e.resultVba, name) == 0 and vt != VARTYPE(kind):
        return "Variant type " & $vt & "; expected " & name & " (" & $kind & ")"
  ""

proc callStub(r: var Run, f: var Frame, fn: pointer, e: Export, c: Command) =
  var refs = newSeq[ptr VARIANT](f.args.len)
  for i in 0 ..< f.args.len:
    refs[i] = addr f.args[i]
  var ret: VARIANT
  let hr = DispCallFunc(
    nil,
    cast[ULONG_PTR](fn),
    CC_STDCALL,
    VT_I4,
    UINT(f.args.len),
    addr f.types[0],
    addr refs[0],
    addr ret,
  )
  if hr != S_OK:
    r.fail(
      c.dll,
      "DispCallFunc could not call " & e.symbol & " in " & c.dll & ": HRESULT 0x" &
        toHex(uint32(hr), 8),
      e.name,
    )
    return
  let status = ret.lVal
  r.output["status"] = %status
  if status == 0:
    r.output["result"] = toJson(addr f.res)
    let problem = resultProblem(e, f.res.vt)
    if problem.len > 0:
      r.fail(
        c.dll,
        e.name & " returned status 0 with a result of " & problem & " (per " & c.manifest &
          ")",
        e.name,
      )
    var back = newJObject()
    for i, p in e.params:
      if p.writeBack:
        back[p.name] = toJson(addr f.values[i])
    if back.len > 0:
      r.output["writeBack"] = back
  else:
    r.output["error"] = %text(addr f.res)

proc runCall(r: var Run, c: Command) =
  let m = readManifest(c.manifest)
  let index = m.find(c.exportName)
  if index < 0:
    var names: seq[string]
    for e in m.exports:
      names.add e.name
    r.fail(
      c.manifest,
      c.manifest & " has no export " & c.exportName & "; it lists " & names.join(", "),
    )
    return
  let e = m.exports[index]
  var f = Frame()
  var dll: HMODULE = 0
  try:
    prepare(f, e, c.args)
    dll = loadDll(r, c)
    if dll != 0:
      let fn = GetProcAddress(dll, cast[LPCSTR](e.symbol.cstring))
      if fn == nil:
        r.fail(
          c.dll,
          c.dll & " has no symbol " & e.symbol & " for export " & e.name & " listed in " &
            m.path,
          e.name,
        )
      else:
        callStub(r, f, fn, e, c)
  except ArgumentError as x:
    r.fail(c.manifest, x.msg & " (per " & c.manifest & ")", e.name)
  finally:
    clear(f)
    if dll != 0:
      discard FreeLibrary(dll)

proc runCheck(r: var Run, c: Command) =
  r.output["dll"] = %c.dll
  r.output["manifest"] = %c.manifest
  let dll = loadDll(r, c)
  if dll != 0:
    try:
      let m = readManifest(c.manifest)
      checkExports(r, dll, c, m)
      if c.bas.len > 0:
        checkModule(r, dll, c, m)
    finally:
      discard FreeLibrary(dll)

proc finish(r: var Run, code: Exit): string =
  ## The command's one JSON object.
  if not r.output.hasKey("status"):
    r.output["ok"] = %(code == exitOk)
  if r.errors.len > 0:
    r.output["errors"] = %r.errors
  $r.output

proc refusal(file, message: string): string =
  ## The object for a usage error or a failure of the tool itself.
  var r = Run(output: newJObject())
  r.fail(file, message)
  finish(r, exitUsage)

proc work(params: seq[string]): (string, Exit) =
  ## One command, run in this process (the child): its JSON object and its exit code.
  var r = Run(output: newJObject())
  try:
    let c = parseCommand(params)
    if c.call:
      runCall(r, c)
    else:
      runCheck(r, c)
  except UsageError as e:
    return (refusal(e.file, e.msg), exitUsage)
  except Exception as e:
    return (refusal("", $e.name & ": " & e.msg), exitUsage)
  let status = r.output.getOrDefault("status")
  let code =
    if r.errors.len > 0 or (status != nil and status.getInt != 0):
      exitFailed
    else:
      exitOk
  (finish(r, code), code)

proc crash(error: string): JsonNode =
  %*{"status": "crash", "error": error}

proc supervise(): int =
  ## Checks the command line, runs the command in a child and prints its one object, or one
  ## that says how the child ended without one.
  var seconds = 0
  try:
    seconds = parseCommand(commandLineParams()).timeout
  except UsageError as e:
    stdout.writeLine(refusal(e.file, e.msg))
    return ord(exitUsage)
  let child = runChild(seconds)
  var parsed: JsonNode = nil
  try:
    parsed = parseJson(child.text)
  except CatchableError:
    parsed = nil
  var o: JsonNode = nil
  result = ord(exitFailed)
  if not child.started:
    o = parseJson(
      refusal(
        "",
        "nimvbacheck could not start its child process: error " & $child.error & ", " &
          osErrorMsg(OSErrorCode(child.error)).strip,
      )
    )
    result = ord(exitUsage)
  elif child.timedOut:
    o = crash("no result within " & $seconds & " s: the command was stopped")
  elif parsed != nil and parsed.kind == JObject and child.code <= uint32(exitUsage):
    o = parsed
    result = int(child.code)
  elif parsed != nil and parsed.kind == JObject:
    o = crash(
      "the process ended with exit code " & exitText(child.code) &
        " after the command finished"
    )
    o["finished"] = parsed
  else:
    o = crash(
      "the DLL ended the process before a result: exit code " & exitText(child.code)
    )
  if child.output.len > 0:
    o["output"] = %child.output
  stdout.writeLine($o)

when isMainModule:
  let params = commandLineParams()
  if params.len > 0 and params[0] == "--child":
    let h =
      if params.len > 1:
        childHandle(params[1])
      else:
        INVALID_HANDLE_VALUE
    if h == INVALID_HANDLE_VALUE:
      stdout.writeLine(
        refusal(
          "",
          "--child is the tool's own option for its child process " &
            "and needs the handle its parent passes; " & usageText,
        )
      )
      quit(ord(exitUsage))
    onUnhandledException = proc(msg: string) {.gcsafe.} =
      {.cast(gcsafe).}:
        writeResult(h, refusal("", msg))
      quit(ord(exitUsage))
    let (text, code) = work(params[2 .. ^1])
    writeResult(h, text)
    quit(ord(code))
  else:
    onUnhandledException = proc(msg: string) {.gcsafe.} =
      {.cast(gcsafe).}:
        stdout.writeLine(refusal("", msg))
      quit(ord(exitUsage))
    quit(supervise())
