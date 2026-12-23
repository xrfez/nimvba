## Under Wine: nimvbacheck is a Windows program that loads and calls a Windows DLL.
## Builds tools/nimvbacheck.nim and the example `examples/mylib/mylib.nim` as `MyLib.dll`,
## with the flags `nim winRelease` uses, and runs the tool on the files that build writes
## and on the hand-written `MyLib_Usage.bas`. Each of the six procs is called; their values
## are tmylib's, and the README's `Demo` arguments where they are literals.
## Saw fail first: with a planted copy left unchanged (the alias, the Declare's parameter,
## the manifest's symbol, either usage call) its check is status 0 where a failure was
## expected; with one planted into the module or usage file that must pass, it is not ok.
## Saw fail first: before the manifest had `cell`, the report had none; without the check of
## `cell`, a module that lost greet's refusal of a cell, or gave addInts one, passes.
## The portable checks caught a missing host and a mismatched module header.
import std/[assertions, json, os, strutils]
import checkhelp

const
  toolExe = build("tools/nimvbacheck.nim", "nimvbacheck.exe", "")
  dllName = build("examples/mylib/mylib.nim", "MyLib.dll", "--app:lib -d:release")
  basText = staticRead(outDir & "/MyLib.bas")
  manifestText = staticRead(outDir & "/MyLib.json")
  usageText = staticRead(root & "/examples/mylib/MyLib_Usage.bas")
  wordBas = staticRead(root & "/tests/golden/MyLib.Word.bas")
  wordManifest = staticRead(root & "/tests/golden/MyLib.Word.json")

proc run(args: varargs[string]): Outcome =
  runTool(toolExe, args)

proc lineOf(text, part: string): int =
  ## The 1-based number of the first line of `text` that holds `part`.
  let at = text.find(part)
  doAssert at >= 0, "no \"" & part & "\""
  text[0 ..< at].count('\n') + 1

proc plant(text, part, by: string): string =
  ## `text` with the one occurrence of `part` replaced.
  doAssert text.count(part) == 1, "not once: \"" & part & "\""
  text.replace(part, by)

proc symbol(name: string): string =
  for e in parseJson(manifestText)["exports"]:
    if e["name"].getStr == name:
      return e["symbol"].getStr
  doAssert false, "the manifest lists " & name

proc main() =
  let dir = getAppDir()
  let dll = dir / dllName
  let bas = dir / "MyLib.bas"
  let work = dir / "work"
  createDir(work)

  proc copyOf(name, text: string): string =
    result = work / name
    writeFile(result, text)

  let usage = copyOf("MyLib_Usage.bas", usageText)

  block dllAndManifest:
    let o = run(dll)
    o.expectResultOk
    var names: seq[string]
    var cells: seq[bool]
    for e in o.json["exports"]:
      doAssert e["status"].getStr == "ok", $e
      names.add e["name"].getStr
      cells.add e["cell"].getBool
    doAssert cells == @[true, true, true, false, false, true], $cells
    doAssert names ==
      @["addInts", "scaleBy", "summarize", "greet", "normalizeRows", "twice"], $names

  block staleManifest:
    let stale = copyOf(
      "Stale.json",
      manifestText.plant("\"" & symbol("addInts") & "\"", "\"addInts_00000000\""),
    )
    run(dll, "--manifest", stale).expectError(
      1,
      dll & " has no symbol addInts_00000000 " & "for export addInts listed in " & stale,
    )

  block generatedModule:
    let o = run(dll, "--bas", bas)
    o.expectResultOk
    doAssert o.json["bas"]["aliases"].getInt >= 6, $o.json

  block moduleHost:
    let word = copyOf("Word.bas", wordBas)
    let manifest = copyOf("Word.json", wordManifest)
    run(dll, "--manifest", manifest, "--bas", word).expectResultOk
    run(dll, "--bas", word).expectError(1, "module header does not match host excel")
    var missing = parseJson(manifestText)
    missing.delete("host")
    let path = copyOf("MissingHost.json", $missing)
    run(dll, "--manifest", path).expectError(2, "field \"host\" is missing")

  block cellRefusal:
    # greet is `vbaExport`, addInts `vbaFormula`: the module must refuse a cell for the one
    # and not for the other.
    const test = "    If TypeName(Application.Caller) = \"Range\" Then\r\n"
    proc refusal(name: string): string =
      test & "        Err.Raise 20003, \"MyLib\", \"" & name &
        " cannot be used in a cell: it is not marked vbaFormula\"\r\n    End If\r\n"

    let greetHeader = "Public Function greet(ByVal name As String) As String\r\n"
    let lost =
      copyOf("Lost.bas", basText.plant(greetHeader & refusal("greet"), greetHeader))
    run(dll, "--bas", lost).expectError(
      1,
      lost & " line " & $basText.lineOf(greetHeader.strip) &
        ": export greet is \"cell\": false, but its function does not first refuse",
    )
    let late = copyOf(
      "Late.bas",
      basText.plant(
        greetHeader & refusal("greet"),
        greetHeader & "    Dim x As Long\r\n" & refusal("greet"),
      ),
    )
    run(dll, "--bas", late).expectError(1, "export greet is \"cell\": false")
    let addHeader =
      "Public Function addInts(ByVal a As Long, ByVal b As Long) As Long\r\n"
    let extra =
      copyOf("Extra.bas", basText.plant(addHeader, addHeader & refusal("addInts")))
    run(dll, "--bas", extra).expectError(
      1,
      "export addInts refuses a call from a worksheet " &
        "cell, but is not a function with \"cell\": false",
    )
    let notBool =
      copyOf("NotBool.json", manifestText.replace("\"cell\": false", "\"cell\": 0"))
    run(dll, "--manifest", notBool).expectError(
      2, "field \"cell\" is not true or false"
    )

  block staleAlias:
    let alias = "Alias \"" & symbol("addInts") & "\""
    let path = copyOf("Alias.bas", basText.plant(alias, "Alias \"addInts_deadbeef\""))
    let o = run(dll, "--bas", path)
    o.expectError(
      1,
      path & " line " & $basText.lineOf(alias) &
        ": Alias \"addInts_deadbeef\" (export addInts) is in neither MyLib.dll nor ",
    )

  block removedParameter:
    let line = basText.lineOf("Alias \"" & symbol("scaleBy") & "\"")
    let path =
      copyOf("Param.bas", basText.plant("ByVal factor As Double, ByRef", "ByRef"))
    run(dll, "--bas", path).expectError(
      1,
      path & " line " & $line &
        ": Declare for export scaleBy parameter factor: expected ByVal factor As Double",
    )

  block handWrittenModule:
    let o = run(dll, "--bas", bas, "--usage", usage)
    o.expectResultOk
    doAssert o.json["usage"]["calls"].getInt >= 7, $o.json

  block unknownName:
    # The scan reports an unknown name when it looks like the library's: `MyLib_...`.
    let call = "MyLib_Put Range(\"K1\"),"
    let path = copyOf("Name.bas", usageText.plant(call, "MyLib_Store Range(\"K1\"),"))
    run(dll, "--bas", bas, "--usage", path).expectError(
      1,
      path & " line " & $usageText.lineOf(call) & ": MyLib_Store is not declared in " &
        bas,
    )

  block wrongArgumentCount:
    let call = "addInts(3, 4)"
    let path = copyOf("Count.bas", usageText.plant(call, "addInts(3)"))
    run(dll, "--bas", bas, "--usage", path).expectError(
      1,
      path & " line " & $usageText.lineOf(call) & ": addInts is called with 1 argument; ",
    )

  proc call(name, args: string): Outcome =
    ## The arguments go through a file: Wine mangles non-ASCII ones on the command line
    ## unless the locale is UTF-8.
    run(dll, "call", name, "@" & copyOf(name & ".json", args))

  proc gives(name, args, expected: string) =
    let o = call(name, args)
    doAssert o.code == 0 and o.json == parseJson(expected), name & args & ": " & o.text

  proc raises(name, args, message: string) =
    let o = call(name, args)
    doAssert o.code == 1 and o.json == %*{"status": 2, "error": message},
      name & args & ": " & o.text

  block calls:
    gives("addInts", "[2, 3]", """{"status": 0, "result": 5}""")
    gives("addInts", "[3, 4]", """{"status": 0, "result": 7}""")
    # The factor left out is the manifest's default, 2.
    for args in ["[[[1, 2], [3, 4]], 2]", "[[[1, 2], [3, 4]]]"]:
      gives("scaleBy", args, """{"status": 0, "result": [[2.0, 4.0], [6.0, 8.0]]}""")
    gives(
      "summarize", """[[[1, "a"], [null, 2], [true, {"error": 7}]]]""",
      """{"status": 0, "result": [["numbers", 2.0], ["rows", 3.0]]}""",
    )
    gives(
      "greet", """["Jörg 😀"]""", """{"status": 0, "result": "hello, Jörg 😀"}"""
    )
    gives("greet", """["Jörg"]""", """{"status": 0, "result": "hello, Jörg"}""")
    raises("greet", """[""]""", "greet: name is empty")
    gives(
      "normalizeRows", "[[[1, 3]]]",
      """{"status": 0, "result": null, "writeBack": {"values": [[0.25, 0.75]]}}""",
    )
    raises("normalizeRows", "[[[1, 2], [0, 0]]]", "normalizeRows: a row sums to zero")
    gives(
      "twice", """[[[1.5, "x", null]]]""",
      """{"status": 0, "result": [[3.0, "x", null]]}""",
    )

  block onlyManifestProcs:
    # `call` takes an export of the manifest; the library's own symbols are not offered.
    doAssert "nimvba_selfcheck" notin manifestText
    call("nimvba_selfcheck", "[]").expectError(
      1,
      " has no export nimvba_selfcheck; it lists " &
        "addInts, scaleBy, summarize, greet, normalizeRows, twice",
    )

main()
