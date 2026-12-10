## The DLL `tcheck` builds as `CheckLib.dll` and checks with `nimvbacheck`. Its manifest and
## modules are hand-written under fixtures/check/, so the stubs' symbols there follow these
## signatures: change one and its `<name>_<hash8>` there too.
import nimvba/exports

proc greet(name: string): string {.vbaExport.} =
  ## Greets a person by name.
  if name.len == 0:
    raise newException(ValueError, "name is empty")
  "héllo, " & name

proc addInts(a, b: int32): int32 {.vbaExport.} = a + b

proc mix(a: int16; b: uint8; c: float32; d: int64; e: float64): float64 {.vbaExport.} =
  ## Every number kind at once; the fifth argument goes on the stack. The manifest gives `e`
  ## the default 0.5 (the export macro takes no defaults yet), so a call may omit it.
  float64(a) + float64(b) + float64(c) + float64(d) + e

proc isOn(flag: bool): bool {.vbaExport.} = flag

var touched = 0

proc touch() {.vbaExport.} = inc touched
