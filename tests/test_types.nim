## test_types.nim — unit tests for the Nim-to-VBA type mapping.

import std/unittest
import nimvba/types

suite "nimTypeToVbaKind":
  test "int32 → vtkLong":
    check nimTypeToVbaKind("int32") == vtkLong
    check nimTypeToVbaKind("cint") == vtkLong

  test "int64 → vtkLongLong":
    check nimTypeToVbaKind("int64") == vtkLongLong
    check nimTypeToVbaKind("clonglong") == vtkLongLong

  test "int16 → vtkInteger":
    check nimTypeToVbaKind("int16") == vtkInteger
    check nimTypeToVbaKind("cshort") == vtkInteger

  test "uint8 / byte → vtkByte":
    check nimTypeToVbaKind("uint8") == vtkByte
    check nimTypeToVbaKind("byte") == vtkByte

  test "float32 → vtkSingle":
    check nimTypeToVbaKind("float32") == vtkSingle
    check nimTypeToVbaKind("cfloat") == vtkSingle

  test "float64 → vtkDouble":
    check nimTypeToVbaKind("float64") == vtkDouble
    check nimTypeToVbaKind("cdouble") == vtkDouble
    check nimTypeToVbaKind("float") == vtkDouble

  test "bool → vtkBoolean":
    check nimTypeToVbaKind("bool") == vtkBoolean

  test "string variants → vtkString":
    check nimTypeToVbaKind("BSTR") == vtkString
    check nimTypeToVbaKind("WideCString") == vtkString
    check nimTypeToVbaKind("cstring") == vtkString

  test "void → vtkVoid":
    check nimTypeToVbaKind("void") == vtkVoid
    check nimTypeToVbaKind("") == vtkVoid

  test "ptr / pointer → vtkLongPtr":
    check nimTypeToVbaKind("ptr")     == vtkLongPtr
    check nimTypeToVbaKind("pointer") == vtkLongPtr

  test "unknown struct name → vtkUnknown":
    check nimTypeToVbaKind("SomeStruct") == vtkUnknown

suite "vbaTypeName":
  test "round-trips through VbaTypeNames array":
    check vbaTypeName(vtkLong) == "Long"
    check vbaTypeName(vtkLongLong) == "LongLong"
    check vbaTypeName(vtkInteger) == "Integer"
    check vbaTypeName(vtkByte) == "Byte"
    check vbaTypeName(vtkSingle) == "Single"
    check vbaTypeName(vtkDouble) == "Double"
    check vbaTypeName(vtkBoolean) == "Long" # mapped to Long for safety
    check vbaTypeName(vtkString) == "String"
    check vbaTypeName(vtkLongPtr) == "LongPtr"
    check vbaTypeName(vtkVoid) == "" # void → Sub, no return type

suite "defaultPassBy":
  test "scalar types are ByVal":
    for k in [
      vtkLong, vtkLongLong, vtkInteger, vtkByte, vtkSingle, vtkDouble, vtkBoolean
    ]:
      check defaultPassBy(k) == pbByVal

  test "non-scalar types are ByRef":
    for k in [vtkString, vtkLongPtr, vtkUnknown]:
      check defaultPassBy(k) == pbByRef
