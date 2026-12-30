## Writes docs/api.md, the Nim API reference, from the doc comments of the public modules.
import std/[json, os, osproc, strutils]

proc apiPage*(root: string): string =
  ## Builds the Markdown reference from the public declarations in a checkout.
  result = """
# Nim API

Import `nimvba` to work with worksheet values and export procs to VBA.
Run `nim apidoc` to rebuild this page from the declarations and comments in `src/`.

[Back to the documentation](index.md)
"""
  for file in ["nimvba.nim", "nimvba/cell.nim", "nimvba/exports.nim"]:
    let (output, code) = execCmdEx(
      quoteShell(getCurrentCompilerExe()) & " jsondoc --raw --os:windows --cpu:amd64 " &
        "--stdout:on --hints:off --warnings:off " & quoteShell(root / "src" / file)
    )
    if code != 0:
      raise newException(OSError, output)
    for entry in parseJson(output)["entries"]:
      let name = entry["name"].getStr
      let doc = entry{"description"}.getStr
      if doc.isEmptyOrWhitespace:
        raise newException(ValueError, name & " has no doc comment")
      let title = if name == "`==`": "Equality (`==`)" else: name
      let decl =
        if entry["type"].getStr == "skMacro":
          "proc twice(x: float64): float64 {." & name & ".} = x * 2"
        else:
          entry["code"].getStr
      result.add "\n### " & title & "\n\n```nim fragment\n" & decl & "\n```\n\n" & doc &
        "\n"

when isMainModule:
  let root = currentSourcePath().parentDir.parentDir
  writeFile(root / "docs/api.md", apiPage(root))
