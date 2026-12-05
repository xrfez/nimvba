## nimvba — bridge VBA/Excel to Nim via a compiled DLL.
##
## Write idiomatic Nim, compile to a ``.dll``, and call your code directly
## from Excel VBA without any C boilerplate.
##
## Quick start
##
## ```nim
## # mylib.nim
## import nimvba
## import std/sequtils
##
## setVbaDllName("mylib.dll")
## nimvbaSetup()
##
## proc nimAdd*(a, b: int32): int32 {.vbaExport.} =
##   a + b
##
## proc nimSum*(data: seq[float64]): float64 {.vbaExport.} =
##   for x in data: result += x
##
## proc nimNormalize*(data: seq[float64]): seq[float64] {.vbaExport.} =
##   let mean = data.foldl(a + b) / float64(data.len)
##   data.mapIt(it - mean)
##
## generateVbaModule("MyLib.bas")
## ```
##
## Compile on Windows
##
## ```sh
## nim c --app:lib --noMain --mm:orc -d:release -o:mylib.dll mylib.nim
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
