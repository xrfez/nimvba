## nimvba makes Nim procedures callable from Excel VBA through a Windows DLL.
##
## `import nimvba` gives an author `{.vbaExport.}`, `{.vbaFormula.}`, `{.vbaMap.}` and
## `Cell`, one worksheet value, with its kinds, constructors, error codes, equality and
## `toNumber` and `tryNumber`. Mark a proc `{.vbaFormula.}` for a function a worksheet
## formula may call, `{.vbaExport.}` for one only VBA code may call (and for a proc with
## no result), and `{.vbaMap.}` for a per-cell function. A complete library and the VBA
## that calls it are in `examples/mylib/`. An export is an ordinary proc:
##
## ```nim
## import nimvba
##
## proc addInts*(a, b: int32): int32 {.vbaFormula.} =
##   a + b
## ```
##
## [Build and run the example in Excel](../examples/mylib/README.md).

from nimvba/cell import
  Cell, CellKind, booleanCell, emptyCell, errNull, errDiv0, errValue, errRef, errName,
  errNum, errNA, errorCell, numberCell, stringCell, toNumber, tryNumber, `==`
from nimvba/exports import vbaExport, vbaFormula, vbaMap

# The rest of `nimvba/` is what the generated code and the generators use; a stub names it
# through the macro, so an author's module does not see it.
export
  Cell, CellKind, booleanCell, emptyCell, errNull, errDiv0, errValue, errRef, errName,
  errNum, errNA, errorCell, numberCell, stringCell, toNumber, tryNumber, `==`
export vbaExport, vbaFormula, vbaMap
