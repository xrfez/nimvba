## What the tests of the guide pages share: reading a page's code blocks, the compiler that
## runs a page's build line, and the check of a page's VBA against the generated module.
import std/[assertions, compilesettings, os, strutils]
import formhelp
from checkhelp import runTool

const isolation = [
  "--hints:off",
  "--warnings:off",
  "--skipParentCfg",
  "--skipUserCfg",
  "--clearNimblePath",
  "--path:" & root & "/src",
  "--path:" & root & "/deps/winim",
]

proc exampleBlocks*(
    page, name, lang: string, expected: int
): seq[string] {.compileTime.} =
  ## The text of each `lang` code block of `page`; fails unless there are `expected`.
  var inside = false
  var text = ""
  for line in page.splitLines:
    if inside and line == "```":
      result.add text
      inside = false
    elif inside:
      text.add line & "\n"
    elif line == "```" & lang:
      inside = true
      text = ""
  doAssert result.len == expected,
    name & " has " & $result.len & " " & lang & " blocks, expected " & $expected

proc guideNim*(): seq[string] {.compileTime.} =
  ## This compiler, cut off from the configuration and packages around it.
  @[getCurrentCompilerExe(), "c"] & @isolation & "--nimcache:cache"

proc guideScript*(lines: string): string {.compileTime.} =
  ## A shell script that runs a page's `lines`, their `nim c` being `guideNim`.
  var options = ""
  for option in isolation:
    options.add " " & quoteShell(option)
  "set -eu\nunset TEMP TMP\n" & "nim() { [ \"$1\" = c ]; shift; " &
    quoteShell(getCurrentCompilerExe()) & " c" & options &
    " --nimcache:cache \"$@\"; }\n" & lines

proc checkGuideUsage*(tool, dll, usage: string) =
  ## Checks a page's VBA against the module built beside `dll`.
  let outcome = runTool(tool, dll, "--bas", dll.changeFileExt("bas"), "--usage", usage)
  doAssert outcome.code == 0, outcome.text
