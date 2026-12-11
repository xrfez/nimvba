## `tools/zigcommand.nim`: the command that runs `zig cc` names the program `zig` on a Windows
## host and the script `tools/zigcc` elsewhere. The Windows form starts with no shell, which is
## how a compile-time build starts it on Windows, and any host with `zig` can run it.
## Saw fail first: with the Windows branch removed, `windows_host` failed; with `other_host`'s
## branch giving `zig cc`, `other_host` failed.
import std/[assertions, os, osproc, strutils]
import ../tools/zigcommand

const root = currentSourcePath().parentDir.parentDir

block windows_host:
  doAssert zigCc(root, windowsHost = true) == "zig cc", zigCc(root, windowsHost = true)

block other_host:
  let cmd = zigCc(root, windowsHost = false)
  doAssert cmd.endsWith("/tools/zigcc") or cmd.endsWith("/tools/zigcc'"), cmd

block starts_without_a_shell:
  if findExe("zig").len > 0:
    let words = zigCc(root, windowsHost = true).splitWhitespace
    let child = startProcess(words[0], args = words[1 .. ^1] & "--version",
      options = {poUsePath, poStdErrToStdOut, poParentStreams})
    doAssert child.waitForExit == 0
    child.close
