# Included by nimvba/marshal and nimvba/abi in a test build (`-d:nimvbaFaults`) only, in place
# of winim's OleAut procs of the same names: each counts a use, fails as Windows does when it
# is the use `failOn` chose, and otherwise calls its slot in `calls`. See nimvba/faults.
# winim's are not imported, so a generic of the including module that is instantiated
# elsewhere still binds these. abi.nim imports all of objbase itself; there the procs here
# are closer in scope and win.

import winim/inc/objbase except
  SysAllocStringLen, SafeArrayCreate, SafeArrayAccessData, SafeArrayUnaccessData,
  SafeArrayDestroy, VariantClear, SafeArrayGetVartype, SafeArrayGetDim,
  SafeArrayGetElemsize, SafeArrayGetLBound, SafeArrayGetUBound
import winim/inc/[windef, winerror]
import nimvba/faults

proc SysAllocStringLen(text: ptr OLECHAR, n: UINT): BSTR {.used.} =
  if failsNow(ocSysAllocStringLen):
    BSTR(nil)
  else:
    calls.sysAllocStringLen(text, n)

proc SafeArrayCreate(
    vt: VARTYPE, dims: UINT, bounds: ptr SAFEARRAYBOUND
): ptr SAFEARRAY {.used.} =
  if failsNow(ocSafeArrayCreate):
    nil
  else:
    calls.safeArrayCreate(vt, dims, bounds)

proc SafeArrayAccessData(sa: ptr SAFEARRAY, data: ptr pointer): HRESULT {.used.} =
  if failsNow(ocSafeArrayAccessData):
    E_UNEXPECTED
  else:
    calls.safeArrayAccessData(sa, data)

proc SafeArrayUnaccessData(sa: ptr SAFEARRAY): HRESULT {.used.} =
  result = calls.safeArrayUnaccessData(sa)
  if failsNow(ocSafeArrayUnaccessData):
    result = E_UNEXPECTED

proc SafeArrayDestroy(sa: ptr SAFEARRAY): HRESULT {.used.} =
  if failsNow(ocSafeArrayDestroy):
    DISP_E_ARRAYISLOCKED
  else:
    calls.safeArrayDestroy(sa)

proc VariantClear(v: ptr VARIANT): HRESULT {.used.} =
  if failsNow(ocVariantClear):
    DISP_E_ARRAYISLOCKED
  else:
    calls.variantClear(v)

proc SafeArrayGetVartype(sa: ptr SAFEARRAY, vt: ptr VARTYPE): HRESULT {.used.} =
  if failsNow(ocSafeArrayGetVartype):
    E_INVALIDARG
  else:
    calls.safeArrayGetVartype(sa, vt)

proc SafeArrayGetDim(sa: ptr SAFEARRAY): UINT {.used.} =
  if failsNow(ocSafeArrayGetDim):
    0
  else:
    calls.safeArrayGetDim(sa)

proc SafeArrayGetElemsize(sa: ptr SAFEARRAY): UINT {.used.} =
  if failsNow(ocSafeArrayGetElemsize):
    0
  else:
    calls.safeArrayGetElemsize(sa)

proc SafeArrayGetLBound(
    sa: ptr SAFEARRAY, axis: UINT, bound: ptr LONG
): HRESULT {.used.} =
  if failsNow(ocSafeArrayGetLBound):
    DISP_E_BADINDEX
  else:
    calls.safeArrayGetLBound(sa, axis, bound)

proc SafeArrayGetUBound(
    sa: ptr SAFEARRAY, axis: UINT, bound: ptr LONG
): HRESULT {.used.} =
  if failsNow(ocSafeArrayGetUBound):
    DISP_E_BADINDEX
  else:
    calls.safeArrayGetUBound(sa, axis, bound)
