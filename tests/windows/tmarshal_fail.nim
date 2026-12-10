## Under Wine: makes each OleAut call of the marshalling layer fail through its fault seam
## (`nimvba/faults`, compiled in by `tmarshal_fail.nims`).
## Without the seam's include in marshal.nim the chosen use does not fail (`seam`: the
## second write fails).
import std/assertions
import winim/inc/[objbase, windef, winerror]
import nimvba/[faults, marshal]

var slotCreates = 0

proc countingCreate(vt: VARTYPE; dims: UINT; bounds: ptr SAFEARRAYBOUND): ptr SAFEARRAY {.
    stdcall, raises: [].} =
  inc slotCreates
  realCalls().safeArrayCreate(vt, dims, bounds)

block seam:
  # The chosen use fails and never reaches the slot; the uses before and after do.
  resetFaults()
  oleCalls.safeArrayCreate = countingCreate
  failOn(ocSafeArrayCreate, 2)
  var outcomes: seq[bool] = @[]
  for i in 1..3:
    var v: VARIANT
    try:
      write[seq[float64]](addr v, @[1.0, 2.0])
      outcomes.add true
      doAssert VariantClear(addr v) == S_OK
    except MarshalError as e:
      doAssert e.msg == "the result could not be allocated", e.msg
      doAssert v.vt == VT_EMPTY, "a failed write leaves the result Empty"
      outcomes.add false
  doAssert outcomes == @[true, false, true], "the second use fails: " & $outcomes
  doAssert uses(ocSafeArrayCreate) == 3, "uses " & $uses(ocSafeArrayCreate)
  doAssert slotCreates == 2, "the failed use never reaches the slot: " & $slotCreates
  resetFaults()
  oleCalls = realCalls()
