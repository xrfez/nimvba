## config.nims — project-level Nim build configuration for nimvba
## Atlas manages nim.cfg for dependency paths; project settings live here.

# Use ORC garbage collector — required for deterministic DLL lifetime management.
switch("gc", "orc")

# When building as a DLL (-d:dll), apply library-specific switches.
when defined(dll):
  switch("app", "lib")
  switch("noMain", "")
  switch("define", "release")
# begin Nimble config (version 2)
when withDir(thisDir(), system.fileExists("nimble.paths")):
  include "nimble.paths"
# end Nimble config
