## nimvba/selfcheck — the fixed values of the self-check, listed here only.
##
## The VBA module's `<Name>_SelfCheck` builds them (`nimvba/codegen` renders this list) and
## the DLL's `nimvba_selfcheck` compares what arrives with the same list (`nimvba/builtins`).

import nimvba/cell

type
  ProbeKind* = enum ## The VBA type a value arrives as; the string is VBA's name for it.
    pkLong = "Long",
    pkLongLong = "LongLong",
    pkDouble = "Double",
    pkBoolean = "Boolean",
    pkString = "String",
    pkEmpty = "Empty",
    pkError = "Error"

  ProbeValue* = object ## One value: its VBA type and what it holds.
    kind*: ProbeKind
    value*: Cell       ## A number is exact in a Double; an error holds the whole 32-bit code.

  Probe* = object ## A one-dimensional Variant array: `values`, then `table` as its last element.
    values*: seq[ProbeValue]
    table*: array[2, array[2, ProbeValue]] ## A 2 x 2 Variant array, by row, then column.

func probe(kind: ProbeKind; value: Cell): ProbeValue =
  ProbeValue(kind: kind, value: value)

const SelfCheckProbe* = Probe(
  values: @[
    probe(pkLong, numberCell(123456)),
    probe(pkLongLong, numberCell(5_000_000_000.0)),         # beyond 2^31
  probe(pkDouble, numberCell(2.5)),
  probe(pkBoolean, booleanCell(true)),
  probe(pkString, stringCell("Jörg \"quoted\"")),
  probe(pkString, stringCell("")),
  probe(pkEmpty, emptyCell()),
  probe(pkError, errorCell(0x800A07FA'i32))],               # CVErr(xlErrNA), `#N/A`
table: [
    [probe(pkDouble, numberCell(1.5)), probe(pkString, stringCell("a"))],
    [probe(pkBoolean, booleanCell(false)), probe(pkLong, numberCell(7))]])
  ## The array a self-check sends and expects back: `nimvba/codegen` renders it into
  ## `<Name>_SelfCheck` and `nimvba_selfcheck` compares what arrives with it, so both sides
  ## agree value for value, type for type.
