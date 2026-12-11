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
  import winim/inc/[objbase, windef], nimvba/marshal
  when defined(nimvbaFaults): include nimvba/faultcalls

  const
    StatusOk* = 0'i32          ## `result` holds the value (Empty for a proc with no result)
    StatusBadArgument* = 1'i32 ## an argument could not be used (invalid UTF-16; a cell of
                               ## the wrong kind; a shape the parameter cannot take);
                               ## `result` holds the message
    StatusRaised* = 2'i32      ## the proc raised an ordinary error, or a result or write-back
                               ## could not be delivered; `result` holds the message
    StatusDefect* = 3'i32      ## a bug Nim detected, or, built with `--noMain`, the starting
                               ## thread called while the library starts; `result` holds the
                               ## message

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

  proc readText*(text: ptr uint16; parameter: string): string {.raises: [ValueError].} =
    ## Converts the UTF-16 text of a BSTR, whose length prefix gives its size (embedded NULs
    ## are kept), strictly to UTF-8 with marshal.nim's `decodeUtf16`, the library's one
    ## conversion. A null pointer is "". Odd byte lengths and unpaired surrogates raise
    ## `ValueError`.
    let fault = decodeUtf16(BSTR(text), result)
    if fault == -1:
      raise newException(ValueError,
        "parameter '" & parameter & "' is not UTF-16 text (odd byte length)")
    if fault > 0:
      raise newException(ValueError, "parameter '" & parameter &
        "' is not valid UTF-16 text (unpaired surrogate at character " & $fault & ")")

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
