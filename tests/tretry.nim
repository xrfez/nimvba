## `startWithRetry` tries a child start again only when it fails with error 1359, at most
## three times (400 ms between tries, 800 ms in all).
## Saw fail first: with the 1359 check removed, error 5 is retried and the starter runs
## three times.
import std/assertions
import ../tools/nimvbacheck/retry

block error5IsNotRetried:
  var calls = 0
  proc start(): int =
    inc calls
    5

  doAssert startWithRetry(start) == 5, "error 5 was not returned"
  doAssert calls == 1, "error 5 was retried: starter called " & $calls & " times"

block boundIsUnderOneSecond:
  doAssert startAttempts == 3
  doAssert startRetryPauseMs * (startAttempts - 1) == 800
  doAssert startRetryPauseMs * (startAttempts - 1) < 1000

block first1359ThenSuccess:
  var calls = 0
  proc start(): int =
    inc calls
    if calls == 1: errorInternalError else: 0

  doAssert startWithRetry(start) == 0, "a second success was not returned"
  doAssert calls == 2, "starter called " & $calls & " times, expected 2"

block threeFailuresGiveTheError:
  var calls = 0
  proc start(): int =
    inc calls
    errorInternalError

  doAssert startWithRetry(start) == errorInternalError,
    "three failures did not return 1359"
  doAssert calls == 3, "starter called " & $calls & " times, expected 3"
