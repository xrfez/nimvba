## Environment for a test runner that a test starts and whose output the test reads.
##
## The runner prints `START` lines when `CI` or `GITHUB_ACTIONS` is set, so a nested runner
## gets this process's environment without those two variables. A test that is about the
## START lines sets them itself.

import std/[os, strtabs]

proc plainEnv*(): StringTableRef =
  ## The current environment without `CI` and `GITHUB_ACTIONS`.
  result = newStringTable(modeCaseSensitive)
  for k, v in envPairs():
    if k notin ["CI", "GITHUB_ACTIONS"]:
      result[k] = v
