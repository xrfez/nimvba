## The command that runs Zig's C compiler, for `config.nims` and the tests, which build the
## kit's 32-bit DLL with it. `tools/zigcc` is a Bash script, and Windows cannot start it.
import std/os

proc zigCc*(root: string; windowsHost: bool): string =
  ## The start of a command line that runs `zig cc`; the compiler's arguments follow it.
  ## On a Windows host it is `zig` with `cc` as its first argument, else the script
  ## `tools/zigcc` under the project folder `root`.
  # `&`, not `/`: in a cross build at compile time `/` uses the target's separator.
  if windowsHost: "zig cc"
  else: quoteShell(root & "/tools/zigcc")
