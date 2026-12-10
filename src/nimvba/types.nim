## nimvba/types — the closed list of Nim types an export takes and returns.
##
## `ExportTypes` is the one table both the `{.vbaExport.}` check and its error message read:
## a type crosses when it resolves to one of these kinds, or is `nimvba/cell`'s `Cell`. An
## alias or a `distinct` type of a supported type resolves to its base, so `type Num = int32`
## crosses as `int32`.

import std/[macros, options, strutils]

type
  ExportType* = enum
    ## A Nim base type that crosses the DLL boundary, as parameter or as result.
    etInt16 = "int16"
    etInt32 = "int32"
    etInt64 = "int64"
    etInt = "int"
    etUInt8 = "uint8"
    etFloat32 = "float32"
    etFloat64 = "float64" ## also written `float`: the same Nim type
    etBool = "bool"
    etString = "string"
    etCell = "Cell"       ## `nimvba/cell`'s `Cell`: recognised by its type, not by a kind

  ExportTypeInfo* = object
    ## How one `ExportType` is recognised and how VBA sees it.
    nimKind*: NimTypeKind ## the kind a resolved type has in a macro (`typeKind`)
    otherName*: string    ## another name of the same Nim type, listed in messages
    vbaType*: string      ## the VBA type the caller works with
    declareType*: string  ## the VBA type of the stub's argument in a `Declare`

const ExportTypes*: array[ExportType, ExportTypeInfo] = [
  etInt16: ExportTypeInfo(nimKind: ntyInt16, vbaType: "Integer", declareType: "Integer"),
  etInt32: ExportTypeInfo(nimKind: ntyInt32, vbaType: "Long", declareType: "Long"),
  etInt64: ExportTypeInfo(nimKind: ntyInt64, vbaType: "LongLong", declareType: "LongLong"),
  etInt: ExportTypeInfo(nimKind: ntyInt, vbaType: "LongLong", declareType: "LongLong"),
  etUInt8: ExportTypeInfo(nimKind: ntyUInt8, vbaType: "Byte", declareType: "Byte"),
  etFloat32: ExportTypeInfo(nimKind: ntyFloat32, vbaType: "Single", declareType: "Single"),
  etFloat64: ExportTypeInfo(nimKind: ntyFloat, otherName: "float", vbaType: "Double",
    declareType: "Double"),
  etBool: ExportTypeInfo(nimKind: ntyBool, vbaType: "Boolean", declareType: "Long"),
  etString: ExportTypeInfo(nimKind: ntyString, vbaType: "String", declareType: "LongPtr"),
  etCell: ExportTypeInfo(nimKind: ntyNone, vbaType: "Variant", declareType: "Variant"),
]
  ## How each `ExportType` is recognised in a resolved Nim type and written in VBA. It has an
  ## entry for every `ExportType`; the export check, its error message and the generated
  ## module all follow it.

func vbaType*(t: ExportType): string =
  ## The VBA type the caller passes or receives for `t`.
  ExportTypes[t].vbaType

func supportedTypes*(): string =
  ## Every name of a supported type, comma-separated, in the order of `ExportType`.
  var names: seq[string]
  for t in ExportType:
    names.add $t
    if ExportTypes[t].otherName.len > 0:
      names.add ExportTypes[t].otherName
  names.join(", ")

func exportTypeOf*(kind: NimTypeKind): Option[ExportType] =
  ## The export type whose resolved kind is `kind`, or none. `etCell` has no kind of its own
  ## (every object has `ntyObject`): it is never the answer.
  for t in etInt16..etString:
    if ExportTypes[t].nimKind == kind:
      return some(t)
  none(ExportType)
