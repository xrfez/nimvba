## nimvba makes Nim procedures callable from Excel VBA through a Windows DLL.
##
## Save this Nim code as ``mylib.nim``.
##
## ```nim
## import nimvba
##
## setVbaDllName("MyLib.dll")
## nimvbaSetup()
##
## proc nimAdd*(a, b: int32): int32 {.vbaExport, raises: [].} =
##   a + b
##
## generateVbaModule("MyLib.bas")
## ```
##
## On Windows, build a Windows x64 DLL for 64-bit Excel. The build also generates
## ``MyLib.bas`` with the VBA declarations for the DLL.
##
## ```
## nim c --app:lib --noMain --mm:orc -d:release -o:MyLib.dll mylib.nim
## ```
##
## In the Excel VBA editor, import ``MyLib.bas`` using **File > Import File**.
## Make ``MyLib.dll`` available on Windows' DLL search path and share it with
## the workbook. Put the following VBA usage code in a separate standard
## module. Run ``Demo`` once to print ``7`` in the Immediate window.
## ``nimvbaInit`` initializes the Nim runtime and must run before any other
## Nim export. A repeat call is harmless and keeps the DLL's state.
##
## ```
## Sub Demo()
##     nimvbaInit
##     Debug.Print nimAdd(3, 4)
## End Sub
## ```

import nimvba/types
import nimvba/variant
import nimvba/registry
import nimvba/exports
import nimvba/codegen
import nimvba/init

export types
export variant
export registry
export exports
export codegen
export init
