## nimvba/types — Nim-to-VBA type mapping tables and helpers.
##
## This module provides the authoritative mapping between Nim types and their
## VBA equivalents, used both at compile time (macro code generation) and
## optionally at runtime for documentation / tooling purposes.

type
  VbaTypeKind* = enum
    ## The VBA type that corresponds to a Nim type in a DLL signature.
    vtkLong     ## 32-bit signed integer  →  VBA ``Long``
    vtkLongLong ## 64-bit signed integer  →  VBA ``LongLong`` (64-bit Office)
    vtkInteger  ## 16-bit signed integer  →  VBA ``Integer``
    vtkByte     ## 8-bit unsigned integer →  VBA ``Byte``
    vtkSingle   ## 32-bit float          →  VBA ``Single``
    vtkDouble   ## 64-bit float          →  VBA ``Double``
    vtkBoolean  ## bool (mapped as Long)  →  VBA ``Long``  (0 / non-zero)
    vtkString   ## BSTR / WideCString     →  VBA ``String``
    vtkLongPtr  ## pointer / handle       →  VBA ``LongPtr``
    vtkVariant  ## COM Variant / seq[T]   →  VBA ``Variant`` (SAFEARRAY or raw)
    vtkVoid     ## no return value        →  Sub (not Function)
    vtkUnknown  ## unrecognised type; falls back to LongPtr

  VbaPassBy* = enum
    ## Whether VBA should pass the argument ByVal or ByRef.
    pbByVal
    pbByRef

  VbaParam* = object ## A fully resolved VBA parameter description.
    name*: string
    vbaType*: VbaTypeKind
    passBy*: VbaPassBy

const VbaTypeNames*: array[VbaTypeKind, string] = [
  "Long", "LongLong", "Integer", "Byte", "Single", "Double", "Long", "String",
  "LongPtr", "Variant", "", "LongPtr",
]

func vbaTypeName*(k: VbaTypeKind): string =
  ## Return the VBA keyword for *k*.
  VbaTypeNames[k]

func nimTypeToVbaKind*(nimType: string): VbaTypeKind =
  ## Map a Nim type name (as it appears in source) to a `VbaTypeKind`.
  ## Unknown types default to ``vtkUnknown`` / ``LongPtr``.
  case nimType
  of "int32", "cint":
    vtkLong
  of "int64", "clonglong", "int":
    vtkLongLong
  of "int16", "cshort":
    vtkInteger
  of "uint8", "cuchar", "byte":
    vtkByte
  of "float32", "cfloat":
    vtkSingle
  of "float64", "cdouble", "float":
    vtkDouble
  of "bool":
    vtkBoolean
  of "BSTR", "WideCString", "VbaString":
    vtkString
  of "cstring", "string":
    # cstring / string are ANSI pointers; VBA passes String as BSTR* (UTF-16).
    # Use VbaString in {.vbaExport.} signatures for correct wide-string ABI.
    # cstring here maps to LongPtr so the VBA Declare is explicit (ByRef As LongPtr).
    vtkLongPtr
  of "void", "":
    vtkVoid
  of "ptr", "pointer":
    vtkLongPtr
  of "VbaVariant", "VARIANT", "variant", "seq":
    vtkVariant
  else:
    vtkUnknown

func defaultPassBy*(k: VbaTypeKind): VbaPassBy =
  ## Scalars are cheapest passed ByVal; everything else ByRef.
  case k
  of vtkLong, vtkLongLong, vtkInteger, vtkByte, vtkSingle, vtkDouble, vtkBoolean:
    pbByVal
  of vtkVariant:
    pbByVal # VBA passes Variant ByVal to DLL Declare
  else:
    pbByRef

func vbaPassByStr*(pb: VbaPassBy): string =
  case pb
  of pbByVal: "ByVal"
  of pbByRef: "ByRef"
