# This example is being replaced.

## basic.nim — nimvba basic example DLL.
##
## Scalar procs only (`int32`, `float64`, `func`), until this example is replaced.
##
## Only `basic` builds a DLL at present; its `.bas` files and the Excel demo in
## examples/basic/README.md predate the new export shape and do not work with it
## until the example is replaced.
##
## Build (Windows, from project root):
##
##   nim c --app:lib --noMain --gc:orc -d:release ^
##         -o:examples/basic/NimBasic.dll examples/basic/basic.nim
##
## Then import ``Basic.bas`` into the Excel VBA IDE (Alt-F11 -> File -> Import).
## Copy ``NimBasic.dll`` to the same folder as your workbook.

import nimvba

setVbaDllName("NimBasic.dll")
nimvbaSetup()

# ── Arithmetic ─────────────────────────────────────────────────────────────

proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
  a + b

proc nimSubtract*(a, b: int32): int32 {.vbaExport.} =
  a - b

proc nimMultiply*(a, b: int32): int32 {.vbaExport.} =
  a * b

proc nimDivide*(a, b: float64): float64 {.vbaExport.} =
  ## Returns 0.0 when b is zero (safe: no exception crosses DLL boundary).
  if b == 0.0:
    0.0
  else:
    a / b

# ── func keyword also works with {.vbaExport.} ─────────────────────────────

func nimSquare*(x: float64): float64 {.vbaExport.} =
  x * x

func nimClamp*(x, lo, hi: float64): float64 {.vbaExport.} =
  ## Clamp x to the range [lo, hi].  func and proc are both supported.
  if x < lo:
    lo
  elif x > hi:
    hi
  else:
    x

# ── Emit the VBA module ────────────────────────────────────────────────────
generateVbaModule("examples/basic/Basic.bas", dllName = "NimBasic.dll")
