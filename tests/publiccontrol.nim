## The control of `publicsurface`: with the modules imported, every use of `publicnames`
## compiles. `tpublic` checks it.

import std/macros
import nimvba/[cell, codegen, excelnames, hosts, registry, types, vbanames]
when defined(windows):
  import winim/inc/[objbase, windef]
  import nimvba/[abi, marshal]

include publicnames

template shown(name: untyped; usable: bool) =
  static:
    doAssert declared(name) and usable, "the use of " & astToStr(name) &
      " does not compile with its module imported"

internalNames(shown)
