## nimvba makes Nim procedures callable from Excel VBA through a Windows DLL.
##
## `import nimvba` gives an author `{.vbaExport.}`, `{.vbaMap.}` and `Cell`, one worksheet
## value, with its kinds, constructors and `toNumber`. A complete library and the VBA that
## calls it are in `examples/mylib/`. In short, save this Nim code as ``mylib.nim``.
##
## ```nim
## import nimvba
##
## proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
##   a + b
## ```
##
## On Windows, build a Windows x64 DLL for 64-bit Excel. The build also writes
## ``MyLib.bas`` (the VBA module) and ``MyLib.json`` (the manifest) beside the DLL, named
## after it.
##
## ```
## nim c --app:lib -d:release -o:MyLib.dll mylib.nim
## ```
##
## In the Excel VBA editor, import ``MyLib.bas`` using **File > Import File** and keep
## ``MyLib.dll`` beside the workbook. Put the following in a separate standard module and
## run ``Demo`` once to print ``7`` in the Immediate window. The module finds and loads the
## DLL, which starts the Nim runtime, and a failure is a VBA error.
##
## ```
## Sub Demo()
##     Debug.Print nimAdd(3, 4)
## End Sub
## ```

from nimvba/cell import Cell, CellKind, booleanCell, emptyCell, errorCell, numberCell,
  stringCell, toNumber
from nimvba/exports import vbaExport, vbaMap

# The rest of `nimvba/` is what the generated code and the generators use; a stub names it
# through the macro, so an author's module does not see it.
export Cell, CellKind, booleanCell, emptyCell, errorCell, numberCell, stringCell, toNumber
export vbaExport, vbaMap
