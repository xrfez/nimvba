## nimvbacheck: checks a nimvba DLL without Excel. A 64-bit Windows console program; on
## Linux it runs under Wine.
##
##   nimvbacheck <dll> [--manifest FILE] [--bas FILE [--usage FILE]]
##   nimvbacheck <dll> [--manifest FILE] call <export> ['<JSON array>'|@<file>]
##
## `<dll>` must be a 64-bit (x64, PE32+) DLL: the headers are read before any load, so a
## 32-bit or non-PE file is a failure in words. The manifest is `<Name>.json` beside the DLL
## unless `--manifest` names another. The DLL is loaded and every manifest `symbol` looked
## up; each export is reported `ok`, `missing`, or `forwarded` (a forwarder, or an address
## outside the loaded image, is not a nimvba export).
##
## `--bas FILE` checks the generated VBA module: it is ASCII, has CRLF line ends and lines
## under 1,024 characters, its `Attribute VB_Name` is the DLL's base name, every `Alias`
## of a `Declare` from this DLL is a symbol of the DLL and of the manifest (a stale alias is
## reported with its export's name and line), and every manifest export has a `Declare`.
## Each such `Declare`'s parameters are checked against the manifest: count, order,
## `ByVal`/`ByRef` and type, then `ByRef result As Variant` (`nv_result` when a parameter
## is already named `result`) and `As Long`. Text is `ByVal ... As LongPtr`; a Boolean is
## `As Long`; a Variant is `ByRef`; `writeBack` makes a non-text parameter `ByRef`.
## Each `Public` wrapper, continuations joined with single spaces, is checked against
## `vbaSignature`, and its result type against `result` when that field is present.
##
## `--usage FILE` (with `--bas`) checks a hand-written module that calls the generated one:
## every call to a procedure the generated module declares `Public` passes an argument count
## its signature allows (`Optional` parameters counted). A `name:=` argument is matched by
## name: an unknown name, a name given twice, a required parameter left out, and a positional
## argument after a named one are each reported with the line. A call inside `Dim` or
## `ReDim` bounds is checked too. So is every `<Module>.<name>` call, and every bare call to
## a name that looks like one of the library's (`<Module>_...`, or an export of the
## manifest), that the module does not declare.
## The scan is not a VBA parser: it handles line continuations, comments, string literals
## and `:`-separated statements, but cannot see calls in `With` blocks or late-bound calls
## (see `nimvbacheck/vbamodule` for the full list).
##
## `call` converts the arguments by the manifest's parameter types (see
## `nimvbacheck/variantjson`). A missing trailing argument takes the parameter's `default`,
## the VBA literal the generator writes (`""` for none, `2`, `0.5`, `True`/`False`,
## `"text"` with doubled quotes). `""` is required and is refused before the DLL is loaded.
## A `\u` escape that is a lone surrogate is refused before JSON is parsed: text must be
## valid UTF-16. `@<file>` reads that array from a UTF-8 file (Wine mangles non-ASCII
## arguments unless the locale is UTF-8, and a long array may not fit on the command line).
## Loading a DLL runs its start code: check only a DLL you trust.
## calls the stub through `DispCallFunc` with a `VARIANT *result` and prints
## `{"status": 0, "result": ...}` (with `"writeBack": {<param>: ...}` for each write-back
## parameter) or `{"status": 2, "error": "greet: name is empty"}`. A wrong argument count
## or kind is refused before the DLL is loaded. A stub that crashes (any error-severity SEH
## exception whose address is in the DLL, including a nil dereference or a stack overflow)
## or calls `quit` prints `{"status":"crash","error":"..."}` and exits 1. The handler is a
## first vectored exception handler, not `SetUnhandledExceptionFilter`: mingw turns an
## unhandled exception into SIGSEGV before that filter runs, and continuing the search lets
## `DispCallFunc` swallow it, so the handler writes the object and calls `ExitProcess`.
## `quit` is the DLL's `exit`, so that import is patched for the call. A Nim exception in
## the tool, including a defect, is one JSON object and exit 2. Every Variant and string
## the tool made is freed before it exits.
##
## Output: one JSON object on standard output: the call's, or `{"ok": true, ...}` or
## `{"ok": false, "errors": [...]}`, where each error has `file`, `message` and, when they
## apply, `export` and `line`. Exit code 0: all good; 1: a check failed, the call returned
## a status, or the stub crashed; 2: a usage error, a file that cannot be read, or a Nim
## exception in the tool.

import std/[json, options, os, strutils, widestrs]
from std/unicode import validateUtf8
import winim/inc/[objbase, windef, winbase, winerror]
import nimvbacheck/[manifest, pe, variantjson, vbamodule]

const usageText = "usage: nimvbacheck <dll> [--manifest FILE] [--bas FILE [--usage FILE]] " &
  "[call <export> ['<JSON array>'|@<file>]]. Non-ASCII on the command line needs a " &
  "UTF-8 locale under Wine, or pass the arguments as @<file>. Loading a DLL runs its " &
  "start code: check only a DLL you trust."

type
  Exit = enum
    exitOk = 0     ## all good
    exitFailed = 1 ## a check failed
    exitUsage = 2  ## a usage error or a file that cannot be read

  UsageError = object of CatchableError
    ## A command line this tool does not take, or a file it cannot read: exit 2.
    file: string ## the file it could not read, "" for the command line

  Command = object
    dll, manifest, bas, usage: string
    call: bool     ## `call`: the other fields below apply
    exportName: string
    args: JsonNode ## the call's arguments, a JSON array

  Frame = object
    ## The arguments of one stub call; every Variant in it is the tool's and is cleared.
    types: seq[VARTYPE]  ## how `DispCallFunc` passes each of `args`
    args: seq[VARIANT]   ## the arguments, the reference to `res` last
    values: seq[VARIANT] ## the Variant each `VARIANT *` parameter points at
    res: VARIANT

  Run = object
    ## What one command found: printed as one JSON object at the end.
    output: JsonNode
    errors: seq[JsonNode]

proc fail(r: var Run; file, message: string; exportName = ""; line = 0) =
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

proc parseCommand(params: seq[string]): Command =
  var i = 0
  proc value(i: var int; option: string): string =
    inc i
    if i >= params.len:
      usage(option & " needs a file name")
    params[i]
  var positional: seq[string]
  while i < params.len:
    let p = params[i]
    if p.startsWith("-"):
      # --name FILE, --name=FILE or --name:FILE
      let cut = p.find({'=', ':'})
      let key = if cut < 0: p else: p[0 ..< cut]
      if key notin ["--manifest", "--bas", "--usage"]:
        usage("unknown option " & p)
      let file = if cut < 0: value(i, key) else: p[cut + 1 .. ^1]
      case key
      of "--manifest": result.manifest = file
      of "--bas": result.bas = file
      else: result.usage = file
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
    let text = argumentText(if positional.len == 4: positional[3] else: "[]")
    let lone = loneSurrogate(text)
    if lone.len > 0:
      usage(lone & " is a lone surrogate; text must be valid UTF-16")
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
    unreadable(path, path & ": cannot read the " & what & " (" &
      getCurrentExceptionMsg().strip & ")")

proc argumentText(arg: string): string =
  ## The JSON array: `arg` itself, or the UTF-8 file named by a leading `@`.
  if arg.len > 0 and arg[0] == '@':
    if arg.len == 1:
      usage("@ needs a file name")
    let path = arg[1 .. ^1]
    result = readText(path, "arguments")
    if validateUtf8(result) >= 0:
      usage(path & " is not valid UTF-8")
  else:
    result = arg

proc readManifest(path: string): Manifest =
  try:
    parseManifest(readText(path, "manifest"), path)
  except ManifestError as e:
    unreadable(path, e.msg)

proc loadDll(r: var Run; c: Command): HMODULE =
  ## Checks the headers, then loads the DLL; 0 when a check failed.
  let problem = dllProblem(readText(c.dll, "DLL"))
  if problem.isSome:
    r.fail(c.dll, c.dll & " is " & problem.get)
    return 0
  let path = newWideCString(absolutePath(c.dll))
  result = LoadLibraryExW(cast[LPCWSTR](toWideCString(path)), 0, LOAD_WITH_ALTERED_SEARCH_PATH)
  if result == 0:
    let code = GetLastError()
    r.fail(c.dll, c.dll & " did not load: error " & $code & ", " &
      osErrorMsg(OSErrorCode(code)).strip)

type SymbolState = enum
  symOk, symMissing, symForwarded

func rd8(p: int): uint8 = cast[ptr uint8](p)[]
func rd16(p: int): uint16 =
  ## Byte loads: an export table need not be aligned, and Zig faults on a misaligned word.
  uint16(rd8(p)) or (uint16(rd8(p + 1)) shl 8)
func rd32(p: int): uint32 =
  uint32(rd16(p)) or (uint32(rd16(p + 2)) shl 16)

func inside(lo, hi, p, n: int): bool =
  n >= 0 and p >= lo and hi >= p and (hi - p) >= n

func imageName(lo, hi, p: int): string =
  ## A NUL-terminated export name, or "" when it does not sit inside the image.
  if not inside(lo, hi, p, 1):
    return
  var i = 0
  while i < 256 and inside(lo, hi, p + i, 1):
    let c = cast[ptr char](p + i)[]
    if c == '\0':
      return
    result.add c
    inc i

proc symbolState(base: HMODULE; symbol: string): SymbolState =
  ## `ok` when the export is this DLL's own code. A forwarder (its RVA is inside the export
  ## directory) or an address outside the loaded image is `forwarded`. `GetProcAddress`
  ## follows forwarders, so it is not enough. Offsets are the PE32+ layout; a read outside
  ## the image is `missing`, not a crash.
  let lo = cast[int](base)
  if rd16(lo) != 0x5A4D:
    return symMissing
  let lfanew = int(rd32(lo + 0x3c))
  if lfanew < 64 or lfanew > 0x1000:
    return symMissing
  let pe = lo + lfanew
  if rd32(pe) != 0x00004550:
    return symMissing
  let opt = pe + 24
  let image = int(rd32(opt + 56))
  if image <= 0 or image > 0x4000_0000:
    return symMissing
  let hi = lo + image
  if not inside(lo, hi, opt, 120):
    return symMissing
  let exportRva = int(rd32(opt + 112))
  let exportSize = int(rd32(opt + 116))
  if exportRva == 0 or exportSize < 40:
    return symMissing
  let exp = lo + exportRva
  if not inside(lo, hi, exp, 40):
    return symMissing
  let n = min(int(rd32(exp + 24)), 100_000)
  let funcTable = lo + int(rd32(exp + 28))
  let nameTable = lo + int(rd32(exp + 32))
  let ordTable = lo + int(rd32(exp + 36))
  if not inside(lo, hi, nameTable, n * 4) or not inside(lo, hi, ordTable, n * 2):
    return symMissing
  var funcRva = -1
  for i in 0 ..< n:
    if imageName(lo, hi, lo + int(rd32(nameTable + i * 4))) == symbol:
      let ord = int(rd16(ordTable + i * 2))
      let slot = funcTable + ord * 4
      if not inside(lo, hi, slot, 4):
        return symMissing
      funcRva = int(rd32(slot))
      break
  if funcRva < 0:
    return symMissing
  if funcRva >= exportRva and funcRva < exportRva + exportSize:
    return symForwarded
  let fn = GetProcAddress(base, cast[LPCSTR](symbol.cstring))
  if fn == nil:
    return symMissing
  let ip = cast[int](fn)
  if ip < lo or ip >= hi: symForwarded else: symOk

proc checkExports(r: var Run; dll: HMODULE; c: Command; m: Manifest) =
  ## Every manifest symbol is this DLL's own export, not a forwarder.
  var list = newJArray()
  for e in m.exports:
    let state = symbolState(dll, e.symbol)
    let status = case state
      of symOk: "ok"
      of symMissing: "missing"
      of symForwarded: "forwarded"
    list.add %*{"name": e.name, "symbol": e.symbol, "status": status}
    if state == symMissing:
      r.fail(c.dll, c.dll & " has no symbol " & e.symbol & " for export " & e.name &
        " listed in " & m.path & ": rebuild the DLL, or the manifest is not this DLL's",
        e.name)
    elif state == symForwarded:
      r.fail(c.dll, c.dll & " symbol " & e.symbol & " for export " & e.name &
        " is forwarded, not a nimvba export", e.name)
  r.output["exports"] = list

func exportOf(symbol: string): string =
  ## The export a stub symbol `<name>_<hash8>` belongs to; `symbol` itself otherwise.
  let cut = symbol.rfind('_')
  if cut > 0 and symbol.len - cut == 9 and allCharsInSet(symbol[cut + 1 .. ^1], HexDigits):
    symbol[0 ..< cut]
  else:
    symbol

func passed(byVal: bool; name, typ: string): string =
  ## `ByVal name As Type` or `ByRef name As Type`.
  (if byVal: "ByVal " else: "ByRef ") & name & " As " & typ

func allowed(s: Signature): string =
  ## "2", "4 to 5", "at least 1".
  if s.maxArgs < 0: "at least " & $s.minArgs
  elif s.minArgs == s.maxArgs: $s.minArgs
  else: $s.minArgs & " to " & $s.maxArgs

proc checkNamed(r: var Run; c: Command; call: Call; sig: Signature; at, written: string) =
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
        r.fail(c.usage, at & written & " passes a positional argument after a named one",
          call.name, call.line)
      elif positional < sig.params.len:
        if seen[positional]:
          r.fail(c.usage, at & written & " gives parameter " & sig.params[positional].name &
            " twice", call.name, call.line)
        seen[positional] = true
        inc positional
    else:
      named = true
      var k = -1
      for j, p in sig.params:
        if cmpIgnoreCase(p.name, name) == 0:
          k = j
      if k < 0:
        r.fail(c.usage, at & written & " has no parameter " & name, call.name, call.line)
      elif seen[k]:
        r.fail(c.usage, at & written & " gives parameter " & sig.params[k].name & " twice",
          call.name, call.line)
      else:
        seen[k] = true
  for j, p in sig.params:
    if not seen[j] and not p.optional:
      r.fail(c.usage, at & written & " leaves out parameter " & p.name, call.name, call.line)

proc checkUsage(r: var Run; c: Command; m: Manifest; bas, module: string) =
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
    let written = (if call.qualified: module & "." else: "") & call.name
    let at = c.usage & " line " & $call.line & ": "
    if k < 0:
      var message = at & written & " is not declared in " & c.bas
      if m.find(call.name) >= 0:
        message.add "; " & m.path & " lists export " & call.name &
          ": import the generated " & c.dll.splitFile.name & ".bas again"
      r.fail(c.usage, message, call.name, call.line)
    elif call.args < procs[k].minArgs or (procs[k].maxArgs >= 0 and
        call.args > procs[k].maxArgs):
      r.fail(c.usage, at & written & " is called with " & $call.args & " argument" &
        (if call.args == 1: "" else: "s") & "; " & c.bas & " line " & $procs[k].line &
        " declares it with " & allowed(procs[k]) & ": " & procs[k].text, call.name, call.line)
    if k >= 0:
      r.checkNamed(c, call, procs[k], at, written)
  r.output["usage"] = %*{"file": c.usage, "calls": found.len}

proc checkStub(r: var Run; c: Command; e: Export; d: Declare) =
  ## The stub `Declare` matches the parameters the manifest derives, plus the trailing
  ## result slot and `As Long`.
  let expected = stubParams(e)
  let at = c.bas & " line " & $d.line & ": Declare for export " & e.name
  let n = min(d.params.len, expected.len)
  for i in 0 ..< n:
    let got = d.params[i]
    let exp = expected[i]
    if got.byVal != exp.byVal or cmpIgnoreCase(got.name, exp.name) != 0 or
        cmpIgnoreCase(got.typ, exp.typ) != 0:
      r.fail(c.bas, at & " parameter " & exp.name & ": expected " &
        passed(exp.byVal, exp.name, exp.typ) & ", got " &
        passed(got.byVal, got.name, got.typ), e.name, d.line)
  if d.params.len < expected.len:
    for i in d.params.len ..< expected.len:
      let p = expected[i]
      r.fail(c.bas, at & " parameter " & p.name & ": expected " &
        passed(p.byVal, p.name, p.typ) & ", the Declare has no such parameter",
        e.name, d.line)
  elif d.params.len > expected.len:
    for i in expected.len ..< d.params.len:
      let p = d.params[i]
      r.fail(c.bas, at & " parameter " & p.name & ": expected no such parameter, got " &
        passed(p.byVal, p.name, p.typ), e.name, d.line)
  if cmpIgnoreCase(d.returns, "Long") != 0:
    let got = if d.returns.len == 0: "no return type" else: "As " & d.returns
    r.fail(c.bas, at & ": expected As Long, got " & got, e.name, d.line)

proc checkWrappers(r: var Run; c: Command; m: Manifest; data: string) =
  ## Each export's `Public` wrapper matches `vbaSignature`, and its result type matches
  ## `result` when that field is present.
  let procs = publicProcs(data)
  for e in m.exports:
    var k = -1
    for i, p in procs:
      if cmpIgnoreCase(p.name, e.name) == 0:
        k = i
        break
    let expected = e.vbaSignature.splitWhitespace.join(" ")
    if k < 0:
      r.fail(c.bas, c.bas & ": export " & e.name & " has no Public " & e.form &
        "; expected " & (if expected.len > 0: expected else: "a vbaSignature"), e.name)
      continue
    let got = procs[k].text
    let at = c.bas & " line " & $procs[k].line & ": export " & e.name
    if expected.len == 0:
      r.fail(c.bas, at & " has no vbaSignature in " & m.path & " to compare with \"" &
        got & "\"", e.name, procs[k].line)
    elif got != expected:
      r.fail(c.bas, at & " wrapper is \"" & got & "\"; expected \"" & expected &
        "\" (vbaSignature)", e.name, procs[k].line)
    if e.resultSeen:
      let gotType = signatureResult(got)
      let expType = if e.hasResult: e.resultVba else: ""
      if cmpIgnoreCase(gotType, expType) != 0:
        r.fail(c.bas, at & " result type is " & (if gotType.len == 0: "nothing" else:
          gotType) & "; expected " & (if expType.len == 0: "nothing" else: expType),
          e.name, procs[k].line)

proc checkModule(r: var Run; dll: HMODULE; c: Command; m: Manifest) =
  ## The generated module's file rules, name, `Declare` aliases, stub shape and wrappers.
  let data = readText(c.bas, "VBA module")
  for p in formatProblems(data, c.bas):
    r.fail(c.bas, p.message, line = p.line)
  let base = c.dll.splitFile.name
  let dllName = c.dll.extractFilename
  let name = moduleName(data)
  if name.isNone:
    r.fail(c.bas, c.bas & " has no Attribute VB_Name line; expected Attribute VB_Name = \"" &
      base & "\"")
  elif name.get[0] != base:
    r.fail(c.bas, c.bas & " is module \"" & name.get[0] & "\" (Attribute VB_Name, line " &
      $name.get[1] & "); expected \"" & base & "\", the DLL's base name", line = name.get[1])
  var declared: seq[string]
  for d in declares(data):
    if cmpIgnoreCase(d.lib, dllName) == 0 or cmpIgnoreCase(d.lib, base) == 0:
      let symbol = if d.alias.len > 0: d.alias else: d.name
      declared.add symbol
      let state = symbolState(dll, symbol)
      let inDll = state == symOk
      let symbolIndex = m.findSymbol(symbol)
      let inManifest = symbolIndex >= 0
      if state == symForwarded:
        r.fail(c.bas, c.bas & " line " & $d.line & ": Alias \"" & symbol &
          "\" is forwarded, not a nimvba export", exportOf(symbol), d.line)
      elif not (inDll and inManifest):
        let exportName = exportOf(symbol)
        var message = c.bas & " line " & $d.line & ": Alias \"" & symbol & "\" (export " &
          exportName & ") is " & (
            if not (inDll or inManifest): "in neither " & dllName & " nor " & m.path
          elif inDll: "in " & dllName & " but not in " & m.path
          else: "in " & m.path & " but not in " & dllName)
        let k = m.find(exportName)
        if k >= 0 and m.exports[k].symbol != symbol:
          message.add "; it lists " & exportName & " as " & m.exports[k].symbol &
            ": the module is stale, import the generated " & base & ".bas again"
        r.fail(c.bas, message, exportName, d.line)
      if inManifest:
        checkStub(r, c, m.exports[symbolIndex], d)
  for e in m.exports:
    if e.symbol notin declared:
      r.fail(c.bas, c.bas & " declares no stub for export " & e.name & " (" & e.symbol &
        " in " & m.path & "): import the generated " & base & ".bas again", e.name)
  checkWrappers(r, c, m, data)
  r.output["bas"] = %*{"file": c.bas, "module": (if name.isSome: name.get[0] else: ""),
    "aliases": declared.len}
  if c.usage.len > 0:
    checkUsage(r, c, m, data, if name.isSome: name.get[0] else: base)

func countText(e: Export): string =
  ## "takes 2 arguments (a, b)", "takes 4 to 5 arguments (...)", "takes no arguments".
  let required = e.requiredParams
  if e.params.len == 0:
    return "takes no arguments"
  result = "takes " & (if required < e.params.len: $required & " to " else: "") &
    $e.params.len & (if e.params.len == 1: " argument (" else: " arguments (")
  for i, p in e.params:
    result.add (if i > 0: ", " else: "") & p.name
  result.add ")"

proc prepare(f: var Frame; e: Export; args: JsonNode) =
  ## Converts the arguments; raises `ArgumentError` for a wrong count or kind. What it made
  ## before a refusal stays in `f` to be cleared.
  if args.len < e.requiredParams or args.len > e.params.len:
    raise newException(ArgumentError, e.name & " " & countText(e) & ", got " & $args.len)
  let n = e.params.len
  f.types = newSeq[VARTYPE](n + 1)
  f.args = newSeq[VARIANT](n + 1)
  f.values = newSeq[VARIANT](n)
  for i, p in e.params:
    let where = e.name & " argument " & $(i + 1) & " (" & p.name & ")"
    let j = if i < args.len: args[i] else: vbaLiteral(p.default, where)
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

var inCall: bool
var callLo, callHi: uint
var crashBuf: array[180, char]

proc addRaw(at: var int; s: cstring) =
  var i = 0
  while s[i] != '\0' and at < crashBuf.high:
    crashBuf[at] = s[i]
    inc at
    inc i

proc addHex(at: var int; code: uint32) =
  const digits = "0123456789ABCDEF"
  addRaw(at, "0x")
  var hex: array[8, char]
  var n = code
  for i in countdown(7, 0):
    hex[i] = digits[int(n and 0xF)]
    n = n shr 4
  for i in 0 .. 7:
    if at < crashBuf.high:
      crashBuf[at] = hex[i]
      inc at

proc addUint(at: var int; n: uint32) =
  if n == 0:
    addRaw(at, "0")
    return
  var buf: array[10, char]
  var v = n
  var i = 10
  while v > 0 and i > 0:
    dec i
    buf[i] = char(ord('0') + int(v mod 10))
    v = v div 10
  while i < 10 and at < crashBuf.high:
    crashBuf[at] = buf[i]
    inc at
    inc i

proc writeStdout(n: int) =
  var wrote: DWORD
  discard WriteFile(GetStdHandle(STD_OUTPUT_HANDLE), addr crashBuf[0], DWORD(n), addr wrote, nil)

proc emitCrash(what: cstring; code: int) =
  ## One crash object, then the process ends. `code` < 0 means there is no exception code.
  var at = 0
  addRaw(at, "{\"status\":\"crash\",\"error\":\"")
  addRaw(at, what)
  if code >= 0:
    addRaw(at, " (exception ")
    addHex(at, uint32(code))
    addRaw(at, ")")
  addRaw(at, "\"}\n")
  writeStdout(at)
  ExitProcess(1)

proc crashWhat(code: uint32): cstring =
  if code == 0xC0000005'u32: "access violation"
  elif code == 0xC00000FD'u32: "stack overflow"
  elif code == 0xC0000094'u32: "integer divide by zero"
  elif code == 0xC000001D'u32: "illegal instruction"
  elif code == 0xC0000409'u32: "stack buffer overrun"
  else: "exception"

proc onStubException(info: ptr EXCEPTION_POINTERS): LONG {.stdcall.} =
  ## First vectored handler, only while a stub is running. mingw reports an unhandled SEH
  ## exception as SIGSEGV before `SetUnhandledExceptionFilter`, and continuing the search
  ## lets `DispCallFunc` swallow it. A handler that runs out of stack on a stack overflow
  ## cannot report that overflow; that case is not separately tested.
  if not inCall or info == nil or info.ExceptionRecord == nil:
    return EXCEPTION_CONTINUE_SEARCH
  let code = uint32(info.ExceptionRecord.ExceptionCode)
  if (code and 0xC0000000'u32) != 0xC0000000'u32:
    return EXCEPTION_CONTINUE_SEARCH
  let ip = cast[uint](info.ExceptionRecord.ExceptionAddress)
  if not ((ip >= callLo and ip < callHi) or ip < 0x10000):
    return EXCEPTION_CONTINUE_SEARCH
  emitCrash(crashWhat(code), int(code))
  EXCEPTION_CONTINUE_SEARCH

proc stubQuit(code: UINT) {.stdcall.} =
  ## Replaces the loaded DLL's `exit` / `ExitProcess` while a stub runs.
  if inCall:
    var at = 0
    addRaw(at, "{\"status\":\"crash\",\"error\":\"the stub called quit (exit code ")
    addUint(at, uint32(code))
    addRaw(at, ")\"}\n")
    writeStdout(at)
    ExitProcess(1)
  ExitProcess(code)

type QuitHook = object
  slot: ptr ULONGLONG
  old: ULONGLONG

var quitHooks: array[24, QuitHook]
var quitHookCount: int

proc cstrEq(a: cstring; b: string): bool =
  var i = 0
  while i < b.len:
    if a[i] == '\0' or a[i] != b[i]:
      return false
    inc i
  a[i] == '\0'

proc isQuitName(name: cstring): bool =
  const names = ["exit", "_exit", "_Exit", "abort", "quick_exit", "ExitProcess",
    "TerminateProcess", "RtlExitUserProcess"]
  for n in names:
    if cstrEq(name, n):
      return true

proc hookSlot(slot: ptr ULONGLONG) =
  if quitHookCount >= quitHooks.len or slot[] == cast[ULONGLONG](stubQuit):
    return
  var old: DWORD
  if VirtualProtect(slot, sizeof(ULONGLONG), PAGE_READWRITE, addr old) == 0:
    return
  quitHooks[quitHookCount] = QuitHook(slot: slot, old: slot[])
  slot[] = cast[ULONGLONG](stubQuit)
  inc quitHookCount
  var ignored: DWORD
  discard VirtualProtect(slot, sizeof(ULONGLONG), old, addr ignored)

proc unhookQuit() =
  while quitHookCount > 0:
    dec quitHookCount
    let h = quitHooks[quitHookCount]
    var old: DWORD
    if h.slot != nil and VirtualProtect(h.slot, sizeof(ULONGLONG), PAGE_READWRITE,
        addr old) != 0:
      h.slot[] = h.old
      var ignored: DWORD
      discard VirtualProtect(h.slot, sizeof(ULONGLONG), old, addr ignored)

proc quitAddresses(): seq[ULONGLONG] =
  for dll in ["kernel32.dll", "kernelbase.dll", "ntdll.dll", "msvcrt.dll", "ucrtbase.dll"]:
    let m = GetModuleHandleA(cast[LPCSTR](cstring(dll)))
    if m == 0:
      continue
    for name in ["ExitProcess", "TerminateProcess", "RtlExitUserProcess", "exit", "_exit",
        "_Exit", "abort", "quick_exit"]:
      let fn = GetProcAddress(m, cast[LPCSTR](cstring(name)))
      if fn != nil:
        let a = cast[ULONGLONG](fn)
        if a notin result:
          result.add a

proc setImage(base: HMODULE) =
  callLo = cast[uint](base)
  callHi = callLo
  let dos = cast[ptr IMAGE_DOS_HEADER](base)
  if dos.e_magic != 0x5A4D:
    return
  let nt = cast[ptr IMAGE_NT_HEADERS](cast[int](base) + int(dos.e_lfanew))
  callHi = callLo + uint(nt.OptionalHeader.SizeOfImage)

proc patchQuit(base: HMODULE) =
  ## Points the DLL's exit imports at `stubQuit` for this call. The tool's own imports
  ## are left alone, so its `ExitProcess` still ends the process.
  let dos = cast[ptr IMAGE_DOS_HEADER](base)
  if dos.e_magic != 0x5A4D:
    return
  let nt = cast[ptr IMAGE_NT_HEADERS](cast[int](base) + int(dos.e_lfanew))
  let dir = nt.OptionalHeader.DataDirectory[IMAGE_DIRECTORY_ENTRY_IMPORT]
  if dir.VirtualAddress == 0:
    return
  let known = quitAddresses()
  var imp = cast[ptr IMAGE_IMPORT_DESCRIPTOR](cast[int](base) + int(dir.VirtualAddress))
  var n = 0
  while imp.Name != 0 and n < 64:
    inc n
    let oft = if imp.union1.OriginalFirstThunk != 0: imp.union1.OriginalFirstThunk
      else: imp.FirstThunk
    var orig = cast[ptr IMAGE_THUNK_DATA](cast[int](base) + int(oft))
    var thunk = cast[ptr IMAGE_THUNK_DATA](cast[int](base) + int(imp.FirstThunk))
    var k = 0
    while orig.u1.AddressOfData != 0 and k < 512:
      inc k
      var take = thunk.u1.Function in known
      if not take and not IMAGE_SNAP_BY_ORDINAL(orig.u1.Ordinal):
        let byName = cast[ptr IMAGE_IMPORT_BY_NAME](cast[int](base) +
          int(orig.u1.AddressOfData))
        take = isQuitName(cast[cstring](addr byName.Name[0]))
      if take:
        hookSlot(addr thunk.u1.Function)
      orig = cast[ptr IMAGE_THUNK_DATA](cast[int](orig) + sizeof(IMAGE_THUNK_DATA))
      thunk = cast[ptr IMAGE_THUNK_DATA](cast[int](thunk) + sizeof(IMAGE_THUNK_DATA))
    imp = cast[ptr IMAGE_IMPORT_DESCRIPTOR](cast[int](imp) + sizeof(IMAGE_IMPORT_DESCRIPTOR))

proc callStub(r: var Run; f: var Frame; fn: pointer; e: Export; c: Command) =
  var refs = newSeq[ptr VARIANT](f.args.len)
  for i in 0 ..< f.args.len:
    refs[i] = addr f.args[i]
  var ret: VARIANT
  let hr = DispCallFunc(nil, cast[ULONG_PTR](fn), CC_STDCALL, VT_I4, UINT(f.args.len),
    addr f.types[0], addr refs[0], addr ret)
  if hr != S_OK:
    r.fail(c.dll, "DispCallFunc could not call " & e.symbol & " in " & c.dll & ": HRESULT 0x" &
      toHex(uint32(hr), 8), e.name)
    return
  let status = ret.lVal
  r.output["status"] = %status
  if status == 0:
    r.output["result"] = toJson(addr f.res)
    var back = newJObject()
    for i, p in e.params:
      if p.writeBack:
        back[p.name] = toJson(addr f.values[i])
    if back.len > 0:
      r.output["writeBack"] = back
  else:
    r.output["error"] = %text(addr f.res)

proc runCall(r: var Run; c: Command) =
  let m = readManifest(c.manifest)
  let index = m.find(c.exportName)
  if index < 0:
    var names: seq[string]
    for e in m.exports:
      names.add e.name
    r.fail(c.manifest, c.manifest & " has no export " & c.exportName & "; it lists " &
      names.join(", "))
    return
  let e = m.exports[index]
  var f = Frame()
  var dll: HMODULE = 0
  try:
    prepare(f, e, c.args)
    dll = loadDll(r, c)
    if dll != 0:
      let state = symbolState(dll, e.symbol)
      if state == symMissing:
        r.fail(c.dll, c.dll & " has no symbol " & e.symbol & " for export " & e.name &
          " listed in " & m.path, e.name)
      elif state == symForwarded:
        r.fail(c.dll, c.dll & " symbol " & e.symbol & " for export " & e.name &
          " is forwarded, not a nimvba export", e.name)
      else:
        let fn = GetProcAddress(dll, cast[LPCSTR](e.symbol.cstring))
        setImage(dll)
        patchQuit(dll)
        inCall = true
        let handler = AddVectoredExceptionHandler(ULONG(1), onStubException)
        try:
          callStub(r, f, fn, e, c)
        finally:
          inCall = false
          if handler != nil:
            discard RemoveVectoredExceptionHandler(handler)
          unhookQuit()
  except ArgumentError as x:
    r.fail(c.manifest, x.msg & " (per " & c.manifest & ")", e.name)
  finally:
    clear(f)
    if dll != 0:
      discard FreeLibrary(dll)

proc runCheck(r: var Run; c: Command) =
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

proc main(): Exit =
  var r = Run(output: newJObject())
  try:
    let c = parseCommand(commandLineParams())
    if c.call: runCall(r, c) else: runCheck(r, c)
    let status = r.output.getOrDefault("status")
    result =
      if r.errors.len > 0 or (status != nil and status.getInt != 0): exitFailed
      else: exitOk
  except UsageError as e:
    r = Run(output: newJObject())
    r.fail(e.file, e.msg)
    result = exitUsage
  except Exception as e:
    r = Run(output: newJObject())
    r.fail("", $e.name & ": " & e.msg)
    result = exitUsage
  if not r.output.hasKey("status"):
    r.output["ok"] = %(result == exitOk)
  if r.errors.len > 0:
    r.output["errors"] = %r.errors
  stdout.writeLine($r.output)

when isMainModule:
  onUnhandledException = proc (msg: string) {.gcsafe.} =
    stdout.writeLine($(%*{"ok": false, "errors": [{"file": "", "message": msg}]}))
    quit(2)
  quit(ord(main()))
