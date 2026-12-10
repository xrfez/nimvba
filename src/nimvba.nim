## nimvba makes Nim procedures callable from Excel VBA through a Windows DLL.
##
## Save this Nim code as ``mylib.nim``.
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
## nim c --app:lib --noMain --mm:orc -d:release -o:MyLib.dll mylib.nim
## ```
##
## In the Excel VBA editor, import ``MyLib.bas`` using **File > Import File** and keep
## ``MyLib.dll`` beside the workbook. Put the following in a separate standard module and
## run ``Demo`` once to print ``7`` in the Immediate window. The module finds and loads the
## DLL, the first call starts the Nim runtime, and a failure is a VBA error.
##
## ```
## Sub Demo()
##     Debug.Print nimAdd(3, 4)
## End Sub
## ```

import nimvba/types
import nimvba/cell
import nimvba/variant
import nimvba/registry
import nimvba/exports
import nimvba/codegen
import nimvba/init

export types
export cell
export variant
export registry
export exports
export codegen
export init
