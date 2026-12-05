## Doubles numeric Excel Value2 cells through an ordinary Nim Cell callback.

import nimvba/[cell, codegen, init, registry, types, worksheet]
from winim/inc/objbase import VARIANT

const dllName = "NimWorksheet.dll"

setVbaDllName(dllName)
nimvbaSetup()

func doubleNumber(cell: Cell): Cell {.raises: [].} =
  if cell.kind == ckNumber:
    numberCell(cell.number * 2.0)
  else:
    cell

proc nimDoubleWorksheetCells*(values: ptr VARIANT): VARIANT {.stdcall, exportc, dynlib, raises: [].} =
  ## Doubles numbers in a borrowed Value2 scalar or rectangle and preserves other cell kinds.
  mapWorksheetCells(values, doubleNumber)

static:
  appendVbaDecl(buildVbaDecl("nimDoubleWorksheetCells",
    @[VbaParam(name: "values", vbaType: vtkVariant, passBy: pbByRef)], vtkVariant, dllName))

generateVbaModule("examples/worksheet/Worksheet.bas", dllName = dllName)
