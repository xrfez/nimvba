## ttypes.nim — the closed list of export types and the hand-written Declare names.
## Saw fail first: giving `etFloat64` the kind ntyFloat64 (a kind no resolved type has: `float64`
## and `float` are one type) fails `float_is_float64`.

import std/[macros, options, strutils]
import nimvba/types

block every_kind_maps_back:
  for t in ExportType:
    doAssert exportTypeOf(ExportTypes[t].nimKind) == some(t), $t

block float_is_float64:
  doAssert exportTypeOf(ntyFloat) == some(etFloat64)

block unsupported_kinds_have_no_export_type:
  for k in [ntyUInt32, ntyUInt, ntyInt8, ntyChar, ntyCString, ntyPointer, ntyPtr, ntyObject,
      ntyTuple, ntyEnum, ntyArray, ntyOpenArray, ntySequence, ntyRange, ntyDistinct]:
    doAssert exportTypeOf(k).isNone, $k

block supported_list_names_every_type:
  doAssert supportedTypes() ==
    "int16, int32, int64, int, uint8, float32, float64, float, bool, string"
  for t in ExportType:
    doAssert $t in supportedTypes().split(", ")

block vba_types:
  doAssert vbaType(etInt16) == "Integer"
  doAssert vbaType(etInt32) == "Long"
  doAssert vbaType(etInt64) == "LongLong"
  doAssert vbaType(etInt) == "LongLong"
  doAssert vbaType(etUInt8) == "Byte"
  doAssert vbaType(etFloat32) == "Single"
  doAssert vbaType(etFloat64) == "Double"
  doAssert vbaType(etBool) == "Boolean"
  doAssert vbaType(etString) == "String"

block declare_types:
  # bool crosses as a 32-bit integer and text as a pointer to its UTF-16 data.
  doAssert ExportTypes[etBool].declareType == "Long"
  doAssert ExportTypes[etString].declareType == "LongPtr"
  doAssert ExportTypes[etInt].declareType == "LongLong"

block vbaTypeName_roundtrip:
  doAssert vbaTypeName(vtkLong) == "Long"
  doAssert vbaTypeName(vtkLongLong) == "LongLong"
  doAssert vbaTypeName(vtkInteger) == "Integer"
  doAssert vbaTypeName(vtkByte) == "Byte"
  doAssert vbaTypeName(vtkSingle) == "Single"
  doAssert vbaTypeName(vtkDouble) == "Double"
  doAssert vbaTypeName(vtkBoolean) == "Long" # mapped to Long for VBA safety
  doAssert vbaTypeName(vtkString) == "String"
  doAssert vbaTypeName(vtkLongPtr) == "LongPtr"
  doAssert vbaTypeName(vtkVariant) == "Variant"
  doAssert vbaTypeName(vtkVoid) == "" # void → Sub, no return type

block pass_by_keywords:
  doAssert vbaPassByStr(pbByVal) == "ByVal"
  doAssert vbaPassByStr(pbByRef) == "ByRef"
