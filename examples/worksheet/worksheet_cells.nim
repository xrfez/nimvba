import nimvba/cell

func doubleNumber*(cell: Cell): Cell {.raises: [].} =
  ## Doubles numeric cells and returns the other worksheet cell kinds unchanged.
  if cell.kind == ckNumber:
    numberCell(cell.number * 2.0)
  else:
    cell
