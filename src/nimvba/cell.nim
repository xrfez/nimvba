## Owned worksheet values for mixed Nim callbacks. Construct a `Cell` with the
## helper for its kind and use `case cell.kind` to select its payload. Mixed
## callbacks can return a cell unchanged to preserve its kind and value.

type
  CellKind* = enum ## The worksheet value stored by a `Cell`.
    ckEmpty,       ## Empty worksheet cell.
    ckNumber,      ## Worksheet number.
    ckBoolean,     ## Worksheet Boolean.
    ckString,      ## Worksheet text, including the empty string.
    ckError        ## Worksheet error.

  Cell* = object         ## A worksheet value with ordinary Nim value semantics. Defaults to Empty.
    case kind*: CellKind ## Selects the active payload.
    of ckEmpty:
      discard
    of ckNumber:
      number*: float64   ## The numeric value.
    of ckBoolean:
      boolean*: bool     ## The Boolean value.
    of ckString:
      text*: string      ## Owned text, including any embedded NUL bytes.
    of ckError:
      errorCode*: int32  ## The exact signed 32-bit worksheet error code.

func emptyCell*(): Cell {.raises: [].} =
  ## Creates an Empty worksheet cell.
  Cell(kind: ckEmpty)

func numberCell*(number: float64): Cell {.raises: [].} =
  ## Creates a numeric worksheet cell.
  Cell(kind: ckNumber, number: number)

func booleanCell*(boolean: bool): Cell {.raises: [].} =
  ## Creates a Boolean worksheet cell.
  Cell(kind: ckBoolean, boolean: boolean)

func stringCell*(text: string): Cell {.raises: [].} =
  ## Creates a text cell. All bytes, including embedded NULs, are preserved.
  Cell(kind: ckString, text: text)

func errorCell*(errorCode: int32): Cell {.raises: [].} =
  ## Creates an error cell with the supplied code.
  Cell(kind: ckError, errorCode: errorCode)
