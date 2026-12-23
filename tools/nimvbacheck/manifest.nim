## The manifest `<Name>.json` beside a DLL: a JSON object with a required `host`
## (excel, word, access, powerpoint, outlook or other) whose `exports` array holds, per
## export, `name`, `symbol`, `form` (`function`, `sub` or `map`), `cell` (a Boolean:
## whether a worksheet cell may use it), `doc`, `params` (each
## `name`, `nim`, `vba`, `writeBack`, `default`), `result` (`{nim, vba}` or null) and
## `vbaSignature`. `default` is VBA literal text (`""` for none). `name`, `symbol`, `form`,
## `cell` and each parameter's `name`, `nim` and `vba` are required; the others may be
## missing. Every export entry must have the boolean `cell`; a manifest without it is
## malformed, exactly as one whose `cell` is not true or false.

import std/[json, strutils]
import ../../src/nimvba/hosts

type
  ArgKind* = enum
    ## How the stub takes an argument, named by the parameter's VBA type.
    akInt16 = "Integer"
    akInt32 = "Long"
    akInt64 = "LongLong"
    akUInt8 = "Byte"
    akFloat32 = "Single"
    akFloat64 = "Double"
    akBool = "Boolean" ## an `int32`: 0 or -1
    akText = "String" ## `const OLECHAR *`, the string's UTF-16 with a BSTR length prefix
    akVariant = "Variant" ## `VARIANT *`: a list, a table or a `Cell`

  Param* = object
    ## One argument of an export: its names, its VBA type, whether the stub
    ## writes it back, and the VBA literal an omitted argument takes.
    name*, nim*: string
    kind*: ArgKind
    writeBack*: bool
      ## the stub may replace the argument's Variant; a Variant parameter only
    default*: string
      ## VBA literal text an omitted argument takes; "" when it is required

  Export* = object
    ## One DLL export: the VBA name, the stub symbol, `form`, the
    ## signature, the parameters and the result.
    name*, symbol*, form*, doc*, vbaSignature*: string
    params*: seq[Param]
    cell*: bool ## a worksheet cell may use it; required, true or false
    resultSeen*: bool ## `result` is present: null, or `{nim, vba}`
    hasResult*: bool ## `result` is `{nim, vba}`, not null
    resultNim*, resultVba*: string

  StubParam* = object
    ## One parameter of the stub's `Declare`, derived from a manifest parameter.
    byVal*: bool
    name*, typ*: string

  Manifest* = object ## The exports of one `<Name>.json`, and the path it was read from.
    host*: VbaHost ## The program for which the module was generated.
    path*: string
    exports*: seq[Export]

  ManifestError* = object of ValueError
    ## The manifest is not JSON or lacks a field this tool needs.

func requiredParams*(e: Export): int =
  ## How many leading arguments a call must give: the ones before the first default.
  result = e.params.len
  for i, p in e.params:
    if p.default.len > 0:
      return i

func find*(m: Manifest, name: string): int =
  ## The index of the export called `name`, or -1.
  for i, e in m.exports:
    if e.name == name:
      return i
  -1

func findSymbol*(m: Manifest, symbol: string): int =
  ## The index of the export whose stub is `symbol`, or -1.
  for i, e in m.exports:
    if e.symbol == symbol:
      return i
  -1

func stubParam(p: Param): StubParam =
  ## How the stub's `Declare` passes `p`: text is `ByVal ... As LongPtr`; a Variant is
  ## `ByRef ... As Variant`; a Boolean is `As Long` (the stub takes an int32).
  if p.kind == akText:
    StubParam(byVal: true, name: p.name, typ: "LongPtr")
  elif p.kind == akBool:
    StubParam(byVal: true, name: p.name, typ: "Long")
  elif p.kind == akVariant:
    StubParam(byVal: false, name: p.name, typ: $p.kind)
  else:
    StubParam(byVal: true, name: p.name, typ: $p.kind)

func stubParams*(e: Export): seq[StubParam] =
  ## The stub `Declare`'s parameters: each of `e.params`, then the result slot, `ByRef ...
  ## As Variant`. A `Declare` may name the slot anything; `result` is the name messages use.
  ## The `Declare` returns `Long`.
  for p in e.params:
    result.add stubParam(p)
  result.add StubParam(byVal: false, name: "result", typ: "Variant")

proc fail(path, where, what: string) {.noreturn.} =
  raise newException(ManifestError, path & ": " & where & ": " & what)

proc text(n: JsonNode, field, path, where: string, required = true): string =
  let v = n.getOrDefault(field)
  if v == nil or v.kind == JNull:
    if required:
      fail(path, where, "field \"" & field & "\" is missing")
  elif v.kind == JString:
    result = v.getStr
  else:
    fail(path, where, "field \"" & field & "\" is not text")

proc readParam(n: JsonNode, path, where: string): Param =
  if n.kind != JObject:
    fail(path, where, "a parameter is not an object")
  result = Param(name: text(n, "name", path, where), nim: text(n, "nim", path, where))
  let vba = text(n, "vba", path, where & " parameter " & result.name)
  try:
    result.kind = parseEnum[ArgKind](vba)
  except ValueError:
    fail(
      path,
      where & " parameter " & result.name,
      "VBA type \"" & vba &
        "\" is not one a stub takes (Integer, Long, LongLong, Byte, Single, Double, Boolean, " &
        "String, Variant)",
    )
  let wb = n.getOrDefault("writeBack")
  result.writeBack = wb != nil and wb.kind == JBool and wb.getBool
  if result.writeBack and result.kind != akVariant:
    fail(
      path,
      where & " parameter " & result.name,
      "\"writeBack\" is true but VBA type \"" & vba &
        "\" is not Variant: only a Variant is written back",
    )
  let d = n.getOrDefault("default")
  if d == nil or d.kind == JNull:
    result.default = ""
  elif d.kind == JString:
    result.default = d.getStr
  else:
    fail(
      path,
      where & " parameter " & result.name,
      "field \"default\" is not the VBA " &
        "literal text (\"\" for none, \"2\", \"0.5\", \"True\", \"\\\"text\\\"\")",
    )

proc readResult(n: JsonNode, path, where: string, e: var Export) =
  let r = n.getOrDefault("result")
  if r == nil:
    return
  e.resultSeen = true
  if r.kind == JNull:
    return
  if r.kind != JObject:
    fail(path, where, "field \"result\" is not an object or null")
  e.hasResult = true
  e.resultNim = text(r, "nim", path, where & " result")
  e.resultVba = text(r, "vba", path, where & " result")

proc readExport(n: JsonNode, path: string, index: int): Export =
  var where = "exports[" & $index & "]"
  if n.kind != JObject:
    fail(path, where, "not an object")
  result = Export(name: text(n, "name", path, where))
  where.add " (" & result.name & ")"
  result.symbol = text(n, "symbol", path, where)
  result.form = text(n, "form", path, where)
  if result.form notin ["function", "sub", "map"]:
    fail(path, where, "form \"" & result.form & "\" is not function, sub or map")
  let cell = n.getOrDefault("cell")
  if cell == nil or cell.kind != JBool:
    fail(path, where, "field \"cell\" is not true or false")
  result.cell = cell.getBool
  result.doc = text(n, "doc", path, where, required = false)
  result.vbaSignature = text(n, "vbaSignature", path, where, required = false)
  let params = n.getOrDefault("params")
  if params == nil or params.kind != JArray:
    fail(path, where, "field \"params\" is missing or not an array")
  for p in params:
    result.params.add readParam(p, path, where)
  readResult(n, path, where, result)

proc parseManifest*(content, path: string): Manifest =
  ## The manifest in `content`, read from `path` (named in every error).
  ## Raises `ManifestError` when it is not JSON or lacks a required field.
  let root =
    try:
      parseJson(content)
    except JsonParsingError, ValueError:
      fail(path, "not JSON", getCurrentExceptionMsg())
  let list =
    if root.kind == JObject:
      root.getOrDefault("exports")
    else:
      nil
  if list == nil or list.kind != JArray:
    fail(path, "top level", "expected an object with an \"exports\" array")
  let host = text(root, "host", path, "top level")
  try:
    result = Manifest(path: path, host: parseHost(host))
  except ValueError as e:
    fail(path, "top level", "invalid host " & e.msg)
  for i, e in list.elems:
    result.exports.add readExport(e, path, i)
