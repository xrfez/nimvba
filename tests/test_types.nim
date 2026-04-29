## test_types.nim — unit tests for the Nim-to-VBA type mapping.

import nimvba/types

block int32_to_vtkLong:
  doAssert nimTypeToVbaKind("int32") == vtkLong
  doAssert nimTypeToVbaKind("cint") == vtkLong

block int64_to_vtkLongLong:
  doAssert nimTypeToVbaKind("int64") == vtkLongLong
  doAssert nimTypeToVbaKind("clonglong") == vtkLongLong

block int16_to_vtkInteger:
  doAssert nimTypeToVbaKind("int16") == vtkInteger
  doAssert nimTypeToVbaKind("cshort") == vtkInteger

block uint8_byte_to_vtkByte:
  doAssert nimTypeToVbaKind("uint8") == vtkByte
  doAssert nimTypeToVbaKind("byte") == vtkByte

block float32_to_vtkSingle:
  doAssert nimTypeToVbaKind("float32") == vtkSingle
  doAssert nimTypeToVbaKind("cfloat") == vtkSingle

block float64_to_vtkDouble:
  doAssert nimTypeToVbaKind("float64") == vtkDouble
  doAssert nimTypeToVbaKind("cdouble") == vtkDouble
  doAssert nimTypeToVbaKind("float") == vtkDouble

block bool_to_vtkBoolean:
  doAssert nimTypeToVbaKind("bool") == vtkBoolean

block string_variants_to_vtkString:
  doAssert nimTypeToVbaKind("BSTR") == vtkString
  doAssert nimTypeToVbaKind("WideCString") == vtkString
  doAssert nimTypeToVbaKind("VbaString") == vtkString

block cstring_string_map_to_vtkLongPtr:
  # cstring and string are ANSI pointers; VBA String ABI is BSTR* (UTF-16).
  # They map to LongPtr so the Declare is unambiguous.  Use VbaString instead.
  doAssert nimTypeToVbaKind("cstring") == vtkLongPtr
  doAssert nimTypeToVbaKind("string") == vtkLongPtr

block void_to_vtkVoid:
  doAssert nimTypeToVbaKind("void") == vtkVoid
  doAssert nimTypeToVbaKind("") == vtkVoid

block ptr_pointer_to_vtkLongPtr:
  doAssert nimTypeToVbaKind("ptr") == vtkLongPtr
  doAssert nimTypeToVbaKind("pointer") == vtkLongPtr

block unknown_type_to_vtkUnknown:
  doAssert nimTypeToVbaKind("SomeStruct") == vtkUnknown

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
  doAssert vbaTypeName(vtkVoid) == "" # void → Sub, no return type

block scalar_types_are_ByVal:
  for k in [vtkLong, vtkLongLong, vtkInteger, vtkByte, vtkSingle, vtkDouble, vtkBoolean]:
    doAssert defaultPassBy(k) == pbByVal

block non_scalar_types_are_ByRef:
  for k in [vtkString, vtkLongPtr, vtkUnknown]:
    doAssert defaultPassBy(k) == pbByRef
