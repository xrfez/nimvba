## Doubles numeric Excel Value2 cells through an ordinary Nim Cell callback.

import nimvba/[codegen, init, registry, types, worksheet]
from winim/inc/objbase import VARIANT

from worksheet_cells import doubleNumber

const dllName = "NimWorksheet.dll"

setVbaDllName(dllName)
nimvbaSetup()

proc nimDoubleWorksheetCells*(values: ptr VARIANT): VARIANT {.stdcall, exportc, dynlib, raises: [].} =
  ## Doubles numbers in a borrowed Value2 scalar or rectangle and preserves other cell kinds.
  mapWorksheetCells(values, doubleNumber)

static:
  appendVbaDecl(buildVbaDecl("nimDoubleWorksheetCells",
    @[VbaParam(name: "values", vbaType: vtkVariant, passBy: pbByRef)], vtkVariant, dllName))

generateVbaModule("examples/worksheet/Worksheet.bas", dllName = dllName)
