## Maps borrowed worksheet values through an ordinary Nim callback on 64-bit Windows.
when defined(windows) and defined(amd64):
  import winim/inc/[objbase, windef, winnls]
  import nimvba/cell

  type Transform = proc(cell: Cell): Cell {.raises: [].}

  const
    VariantArray = VT_ARRAY or VT_VARIANT
    ExcelValueError = 0x800A07DF'i32 # CVErr(xlErrValue)

  proc require(ok: bool) {.inline.} =
    if not ok:
      raise newException(ValueError, "Invalid worksheet value or conversion failure")

  proc check(status: HRESULT) {.inline.} =
    require(status >= 0)

  proc automationLength(length: int): LONG =
    require(length in 0..high(LONG).int)
    result = LONG(length)

  proc readText(text: BSTR): string =
    require(SysStringByteLen(text) mod 2 == 0)
    let units = SysStringLen(text)
    if units == 0: return ""
    let data = cast[ptr WCHAR](text)
    let bytes = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, data, units, nil, 0, nil, nil)
    require(bytes > 0)
    result = newString(bytes)
    require(WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, data, units, addr result[0],
      bytes, nil, nil) == bytes)

  proc readCell(value: VARIANT): Cell =
    case value.vt
    of VT_EMPTY: result = emptyCell()
    of VT_R8: result = numberCell(value.dblVal)
    of VT_R4: result = numberCell(value.fltVal)
    of VT_I1: result = numberCell(cast[int8](value.cVal).float64)
    of VT_UI1: result = numberCell(value.bVal.float64)
    of VT_I2: result = numberCell(value.iVal.float64)
    of VT_UI2: result = numberCell(value.uiVal.float64)
    of VT_INT, VT_I4: result = numberCell(value.lVal.float64)
    of VT_UINT, VT_UI4: result = numberCell(cast[uint32](value.ulVal).float64)
    of VT_BOOL: result = booleanCell(value.boolVal != VARIANT_FALSE)
    of VT_ERROR: result = errorCell(value.scode)
    of VT_BSTR: result = stringCell(readText(value.bstrVal))
    else: raise newException(ValueError, "Unsupported worksheet cell tag")

  proc writeCell(dest: var VARIANT, cell: Cell) =
    # dest is an empty owned slot. Its tag always describes what VariantClear must free.
    case cell.kind
    of ckEmpty: dest.vt = VT_EMPTY
    of ckNumber:
      dest.vt = VT_R8
      dest.dblVal = cell.number
    of ckBoolean:
      dest.vt = VT_BOOL
      dest.boolVal = if cell.boolean: VARIANT_TRUE else: VARIANT_FALSE
    of ckError:
      dest.vt = VT_ERROR
      dest.scode = cell.errorCode
    of ckString:
      let bytes = automationLength(cell.text.len)
      var units = 0'i32
      if bytes > 0:
        units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, addr cell.text[0], bytes, nil, 0)
        require(units > 0)
      dest.vt = VT_BSTR
      dest.bstrVal = SysAllocStringLen(nil, units)
      let data = cast[ptr WCHAR](dest.bstrVal)
      require(data != nil)
      if units > 0:
        require(MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, addr cell.text[0],
          bytes, data, units) == units)

  proc extent(source: ptr SAFEARRAY, axis: UINT): LONG =
    var lower, upper: LONG
    check SafeArrayGetLBound(source, axis, addr lower)
    check SafeArrayGetUBound(source, axis, addr upper)
    result = automationLength(upper.int - lower.int + 1)

  template withSlots(sa: ptr SAFEARRAY, count: int, slots, body: untyped) =
    var data: pointer
    check SafeArrayAccessData(sa, addr data)
    try:
      require(count == 0 or data != nil)
      let slots = cast[ptr UncheckedArray[VARIANT]](data)
      body
    finally:
      check SafeArrayUnaccessData(sa)

  proc mapRectangle(source: ptr SAFEARRAY, transform: Transform, dest: var VARIANT) =
    require(SafeArrayGetDim(source) == 2)
    var kind: VARTYPE
    check SafeArrayGetVartype(source, addr kind)
    require(kind == VT_VARIANT and SafeArrayGetElemsize(source) == sizeof(VARIANT))
    let rows = extent(source, 1)
    let columns = extent(source, 2)
    let count = rows.int * columns.int
    require(count <= high(int) div sizeof(VARIANT))
    var bounds = [SAFEARRAYBOUND(lLbound: 1, cElements: rows),
      SAFEARRAYBOUND(lLbound: 1, cElements: columns)]
    withSlots(source, count, input):
      dest.vt = VariantArray
      dest.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
      require(dest.parray != nil)
      withSlots(dest.parray, count, output):
        # Identical extents give corresponding coordinates the same physical offset.
        for i in 0..<count:
          writeCell(output[i], transform(readCell(input[i])))

  proc mapWorksheetCells*(values: ptr VARIANT, transform: Transform): VARIANT {.raises: [].} =
    ## Borrows a Value2 scalar or a rank-two array of Variants for the duration of the call.
    ## Calls transform with owned Nim cells. Returns a fresh scalar or a one-based array of
    ## the same shape. The caller owns the result and can release it with VariantClear.
    ## Unsupported tags (including objects), invalid shape and conversion failures return
    ## one scalar Excel #VALUE! error. Worksheet errors retain their signed SCODE.
    try:
      require(values != nil and transform != nil)
      if values[].vt == VariantArray:
        mapRectangle(values[].parray, transform, result)
      else:
        writeCell(result, transform(readCell(values[])))
    except CatchableError:
      discard VariantClear(addr result)
      result.vt = VT_ERROR
      result.scode = ExcelValueError
