## nimvba — bridge VBA/Excel to Nim via a compiled DLL.
##
## Write idiomatic Nim, compile to a ``.dll``, and call your code directly
## from Excel VBA without touching any C boilerplate.
##
## Quick start::
##
##   # mylib.nim
##   import nimvba
##
##   setVbaDllName("mylib.dll")
##   nimvbaSetup()
##
##   proc add*(a, b: int32): int32 {.vbaExport.} =
##     a + b
##
##   generateVbaModule("MyLib.bas")
##
## Compile::
##
##   nim c --app:lib --noMain --gc:orc -d:release -o:mylib.dll mylib.nim
##
## Then import ``MyLib.bas`` into your Excel VBA project and call::
##
##   Debug.Print add(3, 4)   ' → 7

import nimvba/types
import nimvba/registry
import nimvba/exports
import nimvba/codegen
import nimvba/init

export types
export registry only setVbaDllName
export exports
export codegen
export init
