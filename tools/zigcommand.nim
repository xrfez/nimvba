## How Zig's C compiler is used, for `config.nims` and the tests: the command that builds the
## kit's 32-bit DLL, and the compiler flags of the Windows x64 DLLs. `tools/zigcc` is a Bash
## script, and Windows cannot start it.
import std/os

proc zigCc*(root: string, windowsHost: bool): string =
  ## The start of a command line that runs `zig cc`; the compiler's arguments follow it.
  ## On a Windows host it is `zig` with `cc` as its first argument, else the script
  ## `tools/zigcc` under the project folder `root`.
  # `&`, not `/`: in a cross build at compile time `/` uses the target's separator.
  if windowsHost:
    "zig cc"
  else:
    quoteShell(root & "/tools/zigcc")

proc winX64Flags*(root: string, windowsHost: bool): seq[string] =
  ## Compiler flags that build for 64-bit Windows. On a Windows host the build is native, with
  ## the compiler Nim is set up with, and only the CPU of the DLL is named. Elsewhere it is a
  ## cross-compile with the script `tools/zigcc` under the project folder `root` as C compiler
  ## and linker.
  # `--cpu:amd64` is on both: the DLL is for 64-bit Excel, whichever Nim builds it.
  if windowsHost:
    @["--cpu:amd64"]
  else:
    let zigcc = root & "/tools/zigcc"
    @[
      "--cc:clang",
      "--clang.exe:" & zigcc,
      "--clang.linkerexe:" & zigcc,
      "--os:windows",
      "--cpu:amd64",
      "--passC:-target x86_64-windows-gnu",
      "--passL:-target x86_64-windows-gnu",
    ]
