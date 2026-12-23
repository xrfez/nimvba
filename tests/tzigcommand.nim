## `tools/zigcommand.nim`: the command that runs `zig cc` names the program `zig` on a Windows
## host and the script `tools/zigcc` elsewhere. The Windows form starts with no shell, which is
## how a compile-time build starts it on Windows, and any host with `zig` can run it. The Windows
## x64 flags cross-compile with that script elsewhere; on a Windows host the build is native.
## Saw fail first: with `zigCc`'s Windows branch removed, `windows_host` failed; with its other
## branch giving `zig cc`, `other_host` failed. With `winX64Flags`' Windows branch removed,
## `windows_host_flags` failed; with `config.nims` passing `true` on every host, `config_flags`
## failed. Without `--skipParentCfg:on` on `nim winFlags`, a checkout nested under another Nim
## project made `config_flags` fail on the outer tree's `tools/zigcc` path.
import std/[assertions, os, osproc, strutils]
import ../tools/zigcommand

const root = currentSourcePath().parentDir.parentDir

block windows_host:
  doAssert zigCc(root, windowsHost = true) == "zig cc", zigCc(root, windowsHost = true)

block other_host:
  let cmd = zigCc(root, windowsHost = false)
  doAssert cmd.endsWith("/tools/zigcc") or cmd.endsWith("/tools/zigcc'"), cmd

block windows_host_flags:
  let flags = winX64Flags(root, windowsHost = true)
  doAssert flags == @["--cpu:amd64"], $flags

block other_host_flags:
  let flags = winX64Flags(root, windowsHost = false)
  let zigcc = root & "/tools/zigcc"
  doAssert flags ==
    @[
      "--cc:clang",
      "--clang.exe:" & zigcc,
      "--clang.linkerexe:" & zigcc,
      "--os:windows",
      "--cpu:amd64",
      "--passC:-target x86_64-windows-gnu",
      "--passL:-target x86_64-windows-gnu",
    ], $flags

block config_flags:
  # `nim --skipParentCfg:on winFlags` prints what this tree's `config.nims` gives this host.
  let (output, code) = execCmdEx(
    quoteShell(getCurrentCompilerExe()) & " --skipParentCfg:on --hints:off winFlags",
    workingDir = root,
  )
  doAssert code == 0, output
  doAssert output.strip.splitLines == winX64Flags(root, defined(windows)), output

block starts_without_a_shell:
  if findExe("zig").len > 0:
    let words = zigCc(root, windowsHost = true).splitWhitespace
    let child = startProcess(
      words[0],
      args = words[1 .. ^1] & "--version",
      options = {poUsePath, poStdErrToStdOut, poParentStreams},
    )
    doAssert child.waitForExit == 0
    child.close
