## nimvba/builtins — the three exports every nimvba DLL carries for its self-check.
##
## `nimvba_about`, `nimvba_echo` and `nimvba_selfcheck` have fixed names, not `<name>_<hash8>`, and the one stub
## shape `int32 __stdcall (<arguments>, VARIANT *result)`. They are compiled once, with this
## module, however many modules of the DLL export, and they are not in the export list or the
## manifest. The VBA module declares only `nimvba_selfcheck`, privately, for
## `<Name>_SelfCheck`. The build rules above are checked at your exported procs, so a library
## that exports no proc of its own is not checked.

{.used.} # imported by `nimvba/exports` for the procs it compiles, not for a name

when defined(windows) and appType == "lib":
  import std/strutils
  import winim/inc/[objbase, windef]
  import nimvba/[abi, cell, codegen, marshal, selfcheck]

  const aboutText =
    "built " & CompileDate & " " & CompileTime & ", nimvba " & NimvbaVersion & ", Nim " &
    NimVersion & ", " & (when defined(release): "release" else: "debug")

  proc nimvbaAbout(
      output: ptr VARIANT
  ): int32 {.exportc: "nimvba_about", dynlib, stdcall, raises: [].} =
    ## `result` gets the text `built <date> <time>, nimvba <version>, Nim <version>,
    ## <debug|release>`: when and how this DLL was built.
    let started = startNim()
    if output == nil:
      return StatusBadArgument
    if not started:
      return fail(
        output, StatusDefect, "nimvba_about", "called while the library is starting"
      )
    try:
      write[string](output, aboutText)
      result = StatusOk
    except CatchableError as e:
      result = fail(output, StatusRaised, "nimvba_about", e.msg)
    except Exception as e:
      result = fail(output, StatusDefect, "nimvba_about", e.msg)

  proc same(c: Cell): Cell =
    c

  proc nimvbaEcho(
      value, output: ptr VARIANT
  ): int32 {.exportc: "nimvba_echo", dynlib, stdcall, raises: [].} =
    ## `result` gets an exact copy of `value`, cell by cell, in its shape: one value, or a
    ## fresh 1-based array of Variants with the same rows and columns. A value that cannot
    ## be a cell is status 1, `nimvba_echo: value: <message>`.
    let started = startNim()
    if output == nil:
      return StatusBadArgument
    if not started:
      return fail(
        output, StatusDefect, "nimvba_echo", "called while the library is starting"
      )
    try:
      try:
        mapCells(value, output, same)
      except MarshalError as e:
        return fail(output, StatusBadArgument, "nimvba_echo", "value: " & e.msg)
      result = StatusOk
    except CatchableError as e:
      result = fail(output, StatusRaised, "nimvba_echo", e.msg)
    except Exception as e:
      result = fail(output, StatusDefect, "nimvba_echo", e.msg)

  proc typeName(vt: VARTYPE): string =
    ## VBA's name for what a Variant of type `vt` holds.
    if (vt and VT_ARRAY.VARTYPE) != 0:
      return "array"
    case vt
    of VT_EMPTY:
      "Empty"
    of VT_NULL:
      "Null"
    of VT_I2:
      "Integer"
    of VT_I4:
      "Long"
    of VT_I8:
      "LongLong"
    of VT_R4:
      "Single"
    of VT_R8:
      "Double"
    of VT_CY:
      "Currency"
    of VT_DATE:
      "Date"
    of VT_DECIMAL:
      "Decimal"
    of VT_BSTR:
      "String"
    of VT_BOOL:
      "Boolean"
    of VT_ERROR:
      "Error"
    of VT_DISPATCH, VT_UNKNOWN:
      "Object"
    else:
      "VARTYPE " & $vt

  proc shown(kind: string, c: Cell): string =
    ## `kind` and the value of `c` as VBA writes it, on one line.
    result = kind
    case c.kind
    of ckEmpty:
      discard
    of ckNumber:
      let whole = kind in ["Integer", "Long", "LongLong"]
      result.add " " & (if whole: $int64(c.number) else: $c.number)
    of ckBoolean:
      result.add(if c.boolean: " True" else: " False")
    of ckString:
      result.add " \""
      for ch in c.text:
        if ch < ' ':
          result.add "\\x" & toHex(ord(ch), 2)
        elif ch == '"':
          result.add "\"\""
        else:
          result.add ch
      result.add '"'
    of ckError:
      result.add " " & $(c.errorCode and 0xFFFF)

  proc matches(a, b: Cell): bool =
    if a.kind != b.kind:
      return false
    case a.kind
    of ckEmpty:
      true
    of ckNumber:
      a.number == b.number
    of ckBoolean:
      a.boolean == b.boolean
    of ckString:
      a.text == b.text
    of ckError:
      a.errorCode == b.errorCode

  proc difference(slot: ptr VARIANT, expected: ProbeValue): string =
    ## "" when the Variant at `slot` is `expected`, else what was expected and what arrived.
    const tags: array[ProbeKind, int] = [
      VT_I4.int, VT_I8.int, VT_R8.int, VT_BOOL.int, VT_BSTR.int, VT_EMPTY.int,
      VT_ERROR.int,
    ]
    let vt = slot[].vt
    var got = typeName(vt)
    try:
      let c = read[Cell](slot)
      if int(vt) == tags[expected.kind] and matches(c, expected.value):
        return ""
      # A Cell holds a number as a Double, which cannot print every LongLong.
      got =
        if vt == VT_I8:
          got & " " & $read[int64](slot)
        else:
          shown(got, c)
    except MarshalError:
      discard # no value to show: an array, an object, Null or broken text
    "expected " & shown($expected.kind, expected.value) & ", arrived " & got

  proc extent(sa: ptr SAFEARRAY, axis: int): tuple[first, count: int] =
    var lower, upper: LONG
    if SafeArrayGetLBound(sa, UINT(axis), addr lower) < 0 or
        SafeArrayGetUBound(sa, UINT(axis), addr upper) < 0:
      raise newException(MarshalError, "the array bounds could not be read")
    (int(lower), int(upper) - int(lower) + 1)

  proc slotAt(sa: ptr SAFEARRAY, indices: var openArray[LONG]): ptr VARIANT =
    var p: pointer
    if SafeArrayPtrOfIndex(sa, addr indices[0], addr p) < 0:
      raise newException(MarshalError, "an array element could not be reached")
    cast[ptr VARIANT](p)

  proc tableDifference(slot: ptr VARIANT, expected: Probe): string =
    ## `difference` for the nested table: "" or the rest of the line after `element N`.
    const wanted = ": expected a 2 x 2 Variant table, arrived "
    if slot[].vt != (VT_ARRAY or VT_VARIANT):
      return wanted & typeName(slot[].vt)
    let sa = slot[].parray
    if SafeArrayGetDim(sa) != 2:
      return wanted & "an array of " & $SafeArrayGetDim(sa) & " dimension(s)"
    let (rows, cols) = (extent(sa, 1), extent(sa, 2))
    if rows.count != 2 or cols.count != 2:
      return wanted & "a " & $rows.count & " x " & $cols.count & " table"
    for r in 0 ..< 2:
      for c in 0 ..< 2:
        var at = [LONG(rows.first + r), LONG(cols.first + c)]
        let why = difference(slotAt(sa, at), expected.table[r][c])
        if why.len > 0:
          return ", row " & $(r + 1) & ", column " & $(c + 1) & ": " & why

  proc compareProbe(probe: ptr VARIANT, expected: Probe): string =
    ## `ok` and the version, or one line naming the first element that differs. A probe
    ## that is not a one-dimensional Variant array of the right length raises
    ## `MarshalError`.
    let length = expected.values.len + 1
    let wanted = "expected a one-dimensional array of " & $length & " Variants"
    if probe == nil or probe[].vt != (VT_ARRAY or VT_VARIANT) or
        SafeArrayGetDim(probe[].parray) != 1:
      raise newException(MarshalError, wanted)
    let sa = probe[].parray
    let (first, count) = extent(sa, 1)
    if count != length:
      raise newException(MarshalError, wanted & ", got " & $count)
    for i in 0 ..< length:
      var at = [LONG(first + i)]
      let slot = slotAt(sa, at)
      let why =
        if i < expected.values.len:
          let found = difference(slot, expected.values[i])
          if found.len > 0:
            ": " & found
          else:
            ""
        else:
          tableDifference(slot, expected)
      if why.len > 0:
        return "element " & $(i + 1) & why
    "ok, nimvba " & NimvbaVersion

  proc nimvbaSelfCheck(
      probe, output: ptr VARIANT
  ): int32 {.exportc: "nimvba_selfcheck", dynlib, stdcall, raises: [].} =
    ## The DLL's half of `<Name>_SelfCheck`. `probe` is the array that function builds from
    ## `SelfCheckProbe`: `result` gets `ok, nimvba <version>` when every element arrived
    ## with its type and value, else one line naming the first that did not, as
    ## `element <n>: expected <type> <value>, arrived <type> <value>`, elements counted from
    ## 1. A probe that is not a one-dimensional Variant array of that length is status 1,
    ## `nimvba_selfcheck: probe: <message>`.
    let started = startNim()
    if output == nil:
      return StatusBadArgument
    if not started:
      return fail(
        output, StatusDefect, "nimvba_selfcheck", "called while the library is starting"
      )
    try:
      try:
        write[string](output, compareProbe(probe, SelfCheckProbe))
      except MarshalError as e:
        return fail(output, StatusBadArgument, "nimvba_selfcheck", "probe: " & e.msg)
      result = StatusOk
    except CatchableError as e:
      result = fail(output, StatusRaised, "nimvba_selfcheck", e.msg)
    except Exception as e:
      result = fail(output, StatusDefect, "nimvba_selfcheck", e.msg)
