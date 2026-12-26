## One export, built three times for the acceptance kit's failure rows: `Gone` (its DLL is
## left out), `Bits` (its DLL replaced by the 32-bit one from `bits32.c`) and `Stale` (its
## module built with `-d:sideNew`, so it names a symbol `Stale.dll` lacks).
import nimvba

when defined(sideNew):
  proc ping*(x: int32): int32 {.vbaExport.} =
    ## Returns `x`.
    x

else:
  proc ping*(): int32 {.vbaExport.} =
    ## Returns 1.
    1
