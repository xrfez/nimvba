## nimvba/abi — the run-time side of the stubs `{.vbaExport.}` generates (Windows).
##
## Every stub has one shape: `int32 __stdcall <name>_<hash8>(<arguments>, VARIANT *result)`.
## Numbers arrive by value, `bool` as an `int32` (non-zero is true) and text as a pointer to
## the UTF-16 data of a BSTR (VBA's `StrPtr`; a null pointer is ""). `result` arrives Empty.
## The stub returns `StatusOk` with the value in `result`, or another status with the text
## `<proc>: <message>` in `result`. Only raw VARIANT and OleAut calls are used here: the stub
## borrows its arguments and writes `result` in place.
##
## The stub starts the Nim runtime itself on the first call into the DLL (`startNim`), so a
## DLL built with `--noMain` needs no start-up call from VBA. Two calls that both arrive
## before that start has finished do not both run it: one runs `NimMain`, the other waits.
## Built with `--noMain`, a call that the starting thread itself makes while the library is
## starting (top-level code that calls back into the DLL) returns `StatusDefect` with the text
## `<proc>: called while the library is starting`; a second thread calling meanwhile waits for
## the start and then runs normally. Built without `--noMain`, Windows starts the runtime when
## the DLL is loaded and such a call runs normally. Calls come
## from the host's one thread (VBA). A call from another thread is not supported beyond
## not corrupting the start.
## The stub catches every exception, Defects included:
## after an overflow or an index error the next call works. Nim has no check for a nil
## dereference or a stack overflow in the proc: they give a wrong result or end the process.

when defined(windows):
  import winim/inc/[objbase, windef]

  const
    StatusOk* = 0'i32          ## `result` holds the value (Empty for a proc with no result)
    StatusBadArgument* = 1'i32 ## an argument could not be read; `result` holds the message
    StatusRaised* = 2'i32      ## the proc raised a `CatchableError`; `result` holds the message
    StatusDefect* = 3'i32      ## the proc raised a Defect, or, built with `--noMain`, was
                               ## called by the starting thread while the library starts;
                               ## `result` holds the message

  proc NimMain() {.importc, cdecl, codegenDecl: "N_LIB_EXPORT N_CDECL($1, $2)$3".}
    # Declared exactly as the compiler defines it in a DLL's main module, so the C compiler
    # accepts this declaration in the same file as the definition.

  # C memory orders. No Nim runtime, and no Windows call: a dynlib load is not safe here.
  const
    orderAcquire = 2
    orderRelease = 3
    orderAcqRel = 4

  proc atomicCas(p: ptr int32; expected: ptr int32; desired, weak, okOrd, failOrd: int32): int32 {.
    importc: "__atomic_compare_exchange_n", nodecl.}
  proc atomicStore(p: ptr int32; value, memorder: int32) {.importc: "__atomic_store_n", nodecl.}
  proc atomicLoad(p: ptr int32; memorder: int32): int32 {.importc: "__atomic_load_n", nodecl.}
  proc pauseSpin() {.importc: "__builtin_ia32_pause", nodecl.}

  var startState {.noinit.}: int32
    # Static C data, zero before anything runs. 0 idle, 1 a stub is inside NimMain, 2
    # started by a stub, or being started by DllMain. A DLL built with --noMain has no
    # DllMain and the first stub call runs NimMain. Without --noMain the DllMain Nim emits
    # runs it when Windows loads the DLL: NimMain runs this module's own initialisation,
    # which claims 2 if the state is still 0, so the stubs do not start that DLL again.

  var starter {.threadvar.}: bool
    # True on the thread whose stub call is inside NimMain. Thread-local C data, false
    # before anything runs: it tells that thread's own call back into the DLL from a
    # second thread, which may wait.

  proc startNim*(): bool {.inline, raises: [].} =
    ## Starts the Nim runtime on the first call into the DLL; true when it has started.
    ## If two threads both arrive before that start has finished, one runs `NimMain` and
    ## the other waits until it has returned. False when the caller is the thread that is
    ## running `NimMain` from its own stub (a `--noMain` build; top-level code that calls
    ## back into the DLL): the start has not finished, and waiting for it would never end.
    ## Built without `--noMain`, Windows starts the runtime when the DLL is loaded, this
    ## returns true, and such a call runs normally. Calls come from the host's one thread
    ## (VBA). A call from another thread is not supported beyond not corrupting the start.
    result = true
    var expected: int32 = 0
    discard atomicCas(addr startState, addr expected, 1, 0, orderAcqRel, orderAcquire)
    if expected == 0:
      starter = true
      NimMain()
      starter = false
      atomicStore(addr startState, 2, orderRelease)
    elif starter:
      result = false
    else:
      while atomicLoad(addr startState, orderAcquire) != 2:
        pauseSpin()

  proc markStartedIfIdle() {.inline, raises: [].} =
    var idle: int32 = 0
    discard atomicCas(addr startState, addr idle, 2, 0, orderRelease, orderAcquire)

  markStartedIfIdle()

  type Units = ptr UncheckedArray[uint16]

  proc addUtf8(s: var string; cp: uint32) =
    if cp < 0x80:
      s.add char(cp)
    elif cp < 0x800:
      s.add char(0xC0 or (cp shr 6))
      s.add char(0x80 or (cp and 0x3F))
    elif cp < 0x10000:
      s.add char(0xE0 or (cp shr 12))
      s.add char(0x80 or ((cp shr 6) and 0x3F))
      s.add char(0x80 or (cp and 0x3F))
    else:
      s.add char(0xF0 or (cp shr 18))
      s.add char(0x80 or ((cp shr 12) and 0x3F))
      s.add char(0x80 or ((cp shr 6) and 0x3F))
      s.add char(0x80 or (cp and 0x3F))

  proc readText*(text: ptr uint16; parameter: string): string {.raises: [ValueError].} =
    ## Converts the UTF-16 text of a BSTR, whose length prefix gives its size (embedded NULs
    ## are kept), strictly to UTF-8. A null pointer is "". Odd byte lengths and unpaired
    ## surrogates raise `ValueError`.
    if text == nil:
      return ""
    let bstr = BSTR(text)
    if SysStringByteLen(bstr) mod 2 != 0:
      raise newException(ValueError,
        "parameter '" & parameter & "' is not UTF-16 text (odd byte length)")
    let n = int(SysStringLen(bstr))
    let units = cast[Units](text)
    result = newStringOfCap(n)
    var i = 0
    while i < n:
      let u = uint32(units[i])
      if u in 0xD800'u32..0xDBFF'u32 and i + 1 < n and
          uint32(units[i + 1]) in 0xDC00'u32..0xDFFF'u32:
        result.addUtf8(0x10000'u32 + ((u - 0xD800) shl 10) + (uint32(units[i + 1]) - 0xDC00))
        i += 2
      elif u in 0xD800'u32..0xDFFF'u32:
        raise newException(ValueError, "parameter '" & parameter &
          "' is not valid UTF-16 text (unpaired surrogate at character " & $(i + 1) & ")")
      else:
        result.addUtf8(u)
        inc i

  proc nextCodePoint(s: string; i: var int): int32 =
    ## Decodes the UTF-8 sequence at `i` and moves past it. An invalid sequence (truncated,
    ## overlong, a surrogate or above U+10FFFF) gives -1 and moves one byte.
    let b0 = uint32(s[i])
    var need = 0
    var cp, least: uint32
    if b0 < 0x80:
      inc i
      return int32(b0)
    elif b0 in 0xC2'u32..0xDF'u32:
      (need, cp, least) = (1, b0 and 0x1F, 0x80'u32)
    elif b0 in 0xE0'u32..0xEF'u32:
      (need, cp, least) = (2, b0 and 0x0F, 0x800'u32)
    elif b0 in 0xF0'u32..0xF4'u32:
      (need, cp, least) = (3, b0 and 0x07, 0x10000'u32)
    else:
      inc i
      return -1
    if i + need >= s.len:
      inc i
      return -1
    for k in 1..need:
      let b = uint32(s[i + k])
      if (b and 0xC0) != 0x80:
        inc i
        return -1
      cp = (cp shl 6) or (b and 0x3F)
    if cp < least or cp > 0x10FFFF or cp in 0xD800'u32..0xDFFF'u32:
      inc i
      return -1
    i += need + 1
    int32(cp)

  proc toBstr(s: string; strict: bool): BSTR {.raises: [ValueError].} =
    ## A fresh BSTR holding `s` as UTF-16. Invalid UTF-8 raises `ValueError` when `strict`,
    ## and becomes U+FFFD otherwise. Nil when the allocation fails.
    var n = 0
    var i = 0
    while i < s.len:
      let at = i
      let cp = nextCodePoint(s, i)
      if cp < 0 and strict:
        raise newException(ValueError,
          "the result is not valid UTF-8 text (byte " & $(at + 1) & ")")
      n += (if cp >= 0x10000: 2 else: 1)
    result = SysAllocStringLen(nil, UINT(n))
    if pointer(result) == nil:
      return
    let units = cast[Units](result)
    var j = 0
    i = 0
    while i < s.len:
      let cp = nextCodePoint(s, i)
      if cp < 0:
        units[j] = 0xFFFD
        inc j
      elif cp >= 0x10000:
        let v = uint32(cp) - 0x10000
        units[j] = uint16(0xD800'u32 + (v shr 10))
        units[j + 1] = uint16(0xDC00'u32 + (v and 0x3FF))
        j += 2
      else:
        units[j] = uint16(cp)
        inc j

  proc reset(output: ptr VARIANT) {.inline.} =
    discard VariantClear(output)

  proc putResult*(output: ptr VARIANT; value: int16) {.raises: [].} =
    ## Writes `value` as `VT_I2`.
    reset(output)
    output[].vt = VT_I2
    output[].iVal = value

  proc putResult*(output: ptr VARIANT; value: int32) {.raises: [].} =
    ## Writes `value` as `VT_I4`.
    reset(output)
    output[].vt = VT_I4
    output[].lVal = value

  proc putResult*(output: ptr VARIANT; value: int64) {.raises: [].} =
    ## Writes `value` as `VT_I8`.
    reset(output)
    output[].vt = VT_I8
    output[].llVal = value

  proc putResult*(output: ptr VARIANT; value: uint8) {.raises: [].} =
    ## Writes `value` as `VT_UI1`.
    reset(output)
    output[].vt = VT_UI1
    output[].bVal = value

  proc putResult*(output: ptr VARIANT; value: float32) {.raises: [].} =
    ## Writes `value` as `VT_R4`.
    reset(output)
    output[].vt = VT_R4
    output[].fltVal = value

  proc putResult*(output: ptr VARIANT; value: float64) {.raises: [].} =
    ## Writes `value` as `VT_R8`.
    reset(output)
    output[].vt = VT_R8
    output[].dblVal = value

  proc putResult*(output: ptr VARIANT; value: bool) {.raises: [].} =
    ## Writes `value` as `VT_BOOL` (True is -1).
    reset(output)
    output[].vt = VT_BOOL
    output[].boolVal = if value: VARIANT_TRUE else: VARIANT_FALSE

  proc putResult*(output: ptr VARIANT; value: string) {.raises: [ValueError].} =
    ## Writes `value` as a fresh `VT_BSTR`. Text that is not valid UTF-8 raises
    ## `ValueError` and leaves `output` as it was.
    let text = toBstr(value, strict = true)
    if pointer(text) == nil:
      raise newException(ValueError, "the result text could not be allocated")
    reset(output)
    output[].vt = VT_BSTR
    output[].bstrVal = text

  proc fail*(output: ptr VARIANT; status: int32; procName, message: string): int32 {.
      raises: [].} =
    ## Writes the text `<procName>: <message>` to `output` and returns `status`. Invalid
    ## UTF-8 in the message becomes U+FFFD; when the text cannot be allocated `output` is
    ## left Empty.
    reset(output)
    let text =
      try: toBstr(procName & ": " & message, strict = false)
      except ValueError: BSTR(nil)
    if pointer(text) != nil:
      output[].vt = VT_BSTR
      output[].bstrVal = text
    status
