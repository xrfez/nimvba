## nimvba/faults — test builds only (`-d:nimvbaFaults`): makes a chosen OleAut call of the
## marshalling layer fail on its Nth use.
##
## Built with the define, `nimvba/marshal` and `nimvba/abi` include `nimvba/faultcalls`,
## whose procs take the names of the OleAut calls those modules make. Each such call counts
## a use here, fails when it is the use `failOn` chose, and otherwise goes to its slot in
## `calls`: the real call, unless a test put its own there to watch what is made and
## freed. Without the define nothing includes or imports this module, and the calls are
## the direct imports of winim.
##
## A failed call does what Windows does when that call fails:
## - `SysAllocStringLen` and `SafeArrayCreate` return nil and allocate nothing.
## - `SafeArrayAccessData`, `SafeArrayDestroy`, `VariantClear`, `SafeArrayGetVartype`,
##   `SafeArrayGetLBound` and `SafeArrayGetUBound` return an error and change nothing.
## - `SafeArrayGetDim` and `SafeArrayGetElemsize` return 0.
## - `SafeArrayUnaccessData` unlocks the array and returns `E_UNEXPECTED`: both of its
##   documented failures (a nil array, an array that is not locked) leave the array unlocked.

import winim/inc/[objbase, windef]

type
  OleCall* = enum
    ## The OleAut calls of `nimvba/marshal` and `nimvba/abi`.
    ocSysAllocStringLen = "SysAllocStringLen"
    ocSafeArrayCreate = "SafeArrayCreate"
    ocSafeArrayAccessData = "SafeArrayAccessData"
    ocSafeArrayUnaccessData = "SafeArrayUnaccessData"
    ocSafeArrayDestroy = "SafeArrayDestroy"
    ocVariantClear = "VariantClear"
    ocSafeArrayGetVartype = "SafeArrayGetVartype"
    ocSafeArrayGetDim = "SafeArrayGetDim"
    ocSafeArrayGetElemsize = "SafeArrayGetElemsize"
    ocSafeArrayGetLBound = "SafeArrayGetLBound"
    ocSafeArrayGetUBound = "SafeArrayGetUBound"

  OleCalls* = object ## Where each call goes when it does not fail.
    sysAllocStringLen*: proc(text: ptr OLECHAR, n: UINT): BSTR {.stdcall, raises: [].}
    safeArrayCreate*: proc(
      vt: VARTYPE, dims: UINT, bounds: ptr SAFEARRAYBOUND
    ): ptr SAFEARRAY {.stdcall, raises: [].}
    safeArrayAccessData*:
      proc(sa: ptr SAFEARRAY, data: ptr pointer): HRESULT {.stdcall, raises: [].}
    safeArrayUnaccessData*: proc(sa: ptr SAFEARRAY): HRESULT {.stdcall, raises: [].}
    safeArrayDestroy*: proc(sa: ptr SAFEARRAY): HRESULT {.stdcall, raises: [].}
    variantClear*: proc(v: ptr VARIANT): HRESULT {.stdcall, raises: [].}
    safeArrayGetVartype*:
      proc(sa: ptr SAFEARRAY, vt: ptr VARTYPE): HRESULT {.stdcall, raises: [].}
    safeArrayGetDim*: proc(sa: ptr SAFEARRAY): UINT {.stdcall, raises: [].}
    safeArrayGetElemsize*: proc(sa: ptr SAFEARRAY): UINT {.stdcall, raises: [].}
    safeArrayGetLBound*: proc(sa: ptr SAFEARRAY, axis: UINT, bound: ptr LONG): HRESULT {.
      stdcall, raises: []
    .}
    safeArrayGetUBound*: proc(sa: ptr SAFEARRAY, axis: UINT, bound: ptr LONG): HRESULT {.
      stdcall, raises: []
    .}

proc realCalls*(): OleCalls =
  ## Every slot set to the real OleAut call.
  OleCalls(
    sysAllocStringLen: SysAllocStringLen,
    safeArrayCreate: SafeArrayCreate,
    safeArrayAccessData: SafeArrayAccessData,
    safeArrayUnaccessData: SafeArrayUnaccessData,
    safeArrayDestroy: SafeArrayDestroy,
    variantClear: VariantClear,
    safeArrayGetVartype: SafeArrayGetVartype,
    safeArrayGetDim: SafeArrayGetDim,
    safeArrayGetElemsize: SafeArrayGetElemsize,
    safeArrayGetLBound: SafeArrayGetLBound,
    safeArrayGetUBound: SafeArrayGetUBound,
  )

var
  calls* = realCalls() ## Where each call goes when it does not fail.
  used: array[OleCall, int]
  chosen: array[OleCall, int]

proc resetFaults*() {.raises: [].} =
  ## Chooses no failure and starts every count of uses again from 0. `calls` is kept.
  used = default(array[OleCall, int])
  chosen = default(array[OleCall, int])

proc failOn*(call: OleCall, nth: int) {.raises: [].} =
  ## Makes the `nth` use of `call` fail, counted from 1 since `resetFaults`; 0 makes none
  ## fail. Each call has one chosen use, so two calls can each fail once in the same run.
  chosen[call] = nth

proc uses*(call: OleCall): int {.raises: [].} =
  ## The uses of `call` since `resetFaults`, failed ones included.
  used[call]

proc failsNow*(call: OleCall): bool {.raises: [].} =
  ## Counts one use of `call`; true when it is the use `failOn` chose.
  inc used[call]
  used[call] == chosen[call]
