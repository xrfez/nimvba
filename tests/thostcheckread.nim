## The public reader task accepts the complete report and refuses unsuccessful or absent rows.
## Saw fail first: the reader task was absent. With each reader check removed separately,
## the corresponding invalid report was accepted.
## Without --skipParentCfg:on an older enclosing checkout gave "invalid command: hostcheckRead".
## The report lies outside the repository: with the task reading `nim hostcheckRead <file>`
## (no `--`) the report's folder became the project folder and the task was "invalid command".
## The UTF-16 report is a BOM plus little-endian code units, not std/encodings: Windows
## has no encoding named UTF-16LE ("cannot find encoding UTF-16LE").
import std/[assertions, os, osproc, strutils, tempfiles, unicode]

const
  nim = getCurrentCompilerExe()
  root = currentSourcePath().parentDir.parentDir
  complete =
    "Row\tResult\tDetail\r\n" & "SelfCheck\tPASS\tok, nimvba 1.0.1\r\n" &
    "Number\tPASS\t7\r\nText\tPASS\thello, Jörg\r\nList\tPASS\t2,4\r\n" &
    "Table\tPASS\t1,2;3,4\r\nCell\tPASS\tTrue\r\nWriteBack\tPASS\t9\r\n" &
    "Sub\tPASS\tcalled\r\nDefault\tPASS\t10\r\nError\tPASS\t20003\r\n" &
    "Unload\tPASS\tunloaded\r\nReload\tPASS\t7\r\n"
  lastRow = "Reload\tPASS\t7\r\n"

proc utf16le(text: string): string =
  ## UTF-16LE bytes of `text`, BOM first. Each code unit is two little-endian bytes.
  result = "\xff\xfe"
  for r in text.runes:
    let cp = int(r)
    if cp <= 0xFFFF:
      result.add char(cp and 0xFF)
      result.add char((cp shr 8) and 0xFF)
    else:
      let c = cp - 0x10000
      let high = 0xD800 + (c shr 10)
      let low = 0xDC00 + (c and 0x3FF)
      result.add char(high and 0xFF)
      result.add char((high shr 8) and 0xFF)
      result.add char(low and 0xFF)
      result.add char((low shr 8) and 0xFF)

proc readReport(text: string, host = "word"): tuple[output: string, exitCode: int] =
  # The report lies in a temporary folder outside the repository; the task runs from its root.
  let folder = createTempDir("HostCheck results ", "")
  createDir(folder / host)
  let path = folder / host / "HostCheck-results.txt"
  defer:
    removeDir(folder)
  writeFile(path, text)
  execCmdEx(
    quoteShellCommand(
      @[nim, "--skipParentCfg:on", "--hints:off", "hostcheckRead", "--", path]
    ),
    workingDir = root,
  )

for text in [complete, utf16le(complete)]:
  for host in ["word", "access", "powerpoint", "outlook"]:
    let good = readReport(text, host)
    doAssert good.exitCode == 0 and "Text\tPASS\thello, Jörg" in good.output and
      "Reload\tPASS\t7" in good.output, host & ": " & good.output

let missing = readReport(complete.replace(lastRow, ""))
doAssert missing.exitCode != 0 and "missing row: Reload" in missing.output,
  "reader accepted missing Reload: " & missing.output

for status in ["FAIL", "NOT RUN"]:
  let bad =
    readReport(complete.replace(lastRow, "Reload\t" & status & "\tinterrupted\r\n"))
  doAssert bad.exitCode != 0 and "Reload\t" & status & "\tinterrupted" in bad.output,
    "reader accepted " & status & ": " & bad.output

let badHeader = readReport(complete.replace("Row\tResult", "Name\tResult"))
doAssert badHeader.exitCode != 0 and "invalid report header" in badHeader.output,
  "reader accepted invalid header: " & badHeader.output

for (text, row) in [
  (complete.replace(lastRow, "Reload\tPASS\r\n"), "Reload"),
  (complete & "Invalid\tPASS\t7\r\n", "Invalid"),
  (complete & lastRow, "Reload"),
]:
  let bad = readReport(text)
  doAssert bad.exitCode != 0 and "invalid result row: " & row in bad.output,
    "reader accepted invalid or duplicate row: " & bad.output
