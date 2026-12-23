## A second module of the `tforms` DLL: its exports join the same list and files, and the
## built-in exports are still emitted once.
import nimvba/exports

proc fromSecond(a: int32): int32 {.vbaExport.} =
  a + 1
