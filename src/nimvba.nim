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
## In a fresh clone, run ``nim depsSync`` once first (it needs Git and fetches winim into
## ``deps/``).
## The ``nim c`` line is for building on Windows, from the repository root, as a Windows x64
## DLL for 64-bit Excel. On Linux the same DLL is cross-built with ``nim winRelease``
## (Zig and Bash). Either way the build writes ``bin/MyLib.dll``, ``bin/MyLib.bas`` and
## ``bin/MyLib.json``.
##
## ```
## nim c --app:lib -d:release -o:bin/MyLib.dll examples/mylib/mylib.nim
## ```
##
## ```
## nim winRelease
## ```
##
## In the Excel VBA editor, import ``bin/MyLib.bas`` and ``examples/mylib/MyLib_Usage.bas``
## using **File > Import File** and keep the DLL beside the workbook. The module finds
## and loads the DLL, which starts the Nim runtime, and a failure is a VBA error. Run
## ``Demo`` on an empty sheet: it works on the active sheet and overwrites ``A1:D10``,
## ``F1:I10`` and ``K1:L2``.
##
## ```
## Sub Demo()
##     ' Works on the active sheet and overwrites A1:D10, F1:I10 and K1:L2.
##     Dim v As Variant
##     Range("A1:D10").Value2 = Evaluate("ROW(1:10)+COLUMN(A:D)")
##     Debug.Print addInts(3, 4)
##     Range("F1:I10").Value2 = scaleBy(Range("A1:D10").Value2, 3)
##     MyLib_Put Range("K1"), summarize(Range("A1:D10").Value2)
##     Debug.Print greet("J" & ChrW(246) & "rg")
##     v = Range("A1:D10").Value2: normalizeRows v: Range("A1:D10").Value2 = v
##     On Error Resume Next
##     Debug.Print greet("")
##     Debug.Print "Error " & Err.Number & ": " & Err.Description
##     On Error GoTo 0
## End Sub
## ```
##
## In the sheet, ``A1:D10`` holds sample numbers rewritten so that each row sums to 1,
## ``F1:I10`` the sample numbers times 3, and ``K1:L2`` the counts of numbers (40) and of
## rows (10). The Immediate window (Ctrl+G) shows, line by line:
##
## ```
## 7
## hello, Jörg
## Error 20003: greet: name is empty
## ```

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
