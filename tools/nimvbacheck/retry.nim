## Trying again when nimvbacheck cannot start its child.

import std/os

const
  errorInternalError* = 1359 ## `ERROR_INTERNAL_ERROR`, the only start error tried again
  startAttempts* = 3         ## how many times the start is tried
  startRetryPauseMs* = 400   ## between tries; two pauses are 800 ms, under a second

proc startWithRetry*(start: proc(): int): int =
  ## Calls `start` up to `startAttempts` times and returns the last error code (0 is
  ## success). Wine's CreateProcessW returns 1359 while the previous tool process's job
  ## is still being torn down, so only that error is tried again.
  for attempt in 1 .. startAttempts:
    result = start()
    if result != errorInternalError or attempt == startAttempts:
      return
    sleep(startRetryPauseMs)
