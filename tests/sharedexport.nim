## An export in a second module: `texports` checks that the compile-time list holds it too.
import nimvba/exports

proc nimTwice*(x: float64): float64 {.vbaExport.} =
  ## Doubles a number.
  2 * x
