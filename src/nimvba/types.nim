## nimvba/types — the closed list of Nim types an export takes and returns.
##
## `ExportTypes` is the one table both the `{.vbaExport.}` check and its error message read:
## a type crosses when it resolves to one of these kinds. An alias or a `distinct` type of a
## supported type resolves to its base, so `type Num = int32` crosses as `int32`.
##
## The older `Declare` description types (`VbaTypeKind`, `VbaParam`) stay for hand-written
## declarations next to generated ones.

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
]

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
  ## The export type whose resolved kind is `kind`, or none.
  for t in ExportType:
    if ExportTypes[t].nimKind == kind:
      return some(t)
  none(ExportType)

type
  VbaTypeKind* = enum
    ## The VBA type of a parameter in a hand-written `Declare`.
    vtkLong     ## 32-bit signed integer  →  VBA ``Long``
    vtkLongLong ## 64-bit signed integer  →  VBA ``LongLong`` (64-bit Office)
    vtkInteger  ## 16-bit signed integer  →  VBA ``Integer``
    vtkByte     ## 8-bit unsigned integer →  VBA ``Byte``
    vtkSingle   ## 32-bit float          →  VBA ``Single``
    vtkDouble   ## 64-bit float          →  VBA ``Double``
    vtkBoolean  ## bool (mapped as Long)  →  VBA ``Long``  (0 / non-zero)
    vtkString   ## BSTR                  →  VBA ``String``
    vtkLongPtr  ## pointer / handle       →  VBA ``LongPtr``
    vtkVariant  ## COM Variant           →  VBA ``Variant``
    vtkVoid     ## no return value        →  Sub (not Function)

  VbaPassBy* = enum
    ## Whether VBA should pass the argument ByVal or ByRef.
    pbByVal
    pbByRef

  VbaParam* = object ## A parameter of a hand-written `Declare`.
    name*: string
    vbaType*: VbaTypeKind
    passBy*: VbaPassBy

const VbaTypeNames*: array[VbaTypeKind, string] = [
  "Long", "LongLong", "Integer", "Byte", "Single", "Double", "Long", "String",
  "LongPtr", "Variant", "",
]

func vbaTypeName*(k: VbaTypeKind): string =
  ## Return the VBA keyword for *k*.
  VbaTypeNames[k]

func vbaPassByStr*(pb: VbaPassBy): string =
  ## The VBA keyword for *pb*: ``ByVal`` or ``ByRef``.
  case pb
  of pbByVal: "ByVal"
  of pbByRef: "ByRef"
