## Under Wine: borrows Variants through oleaut32. Leaving an array locked, or
## skipping by-reference resolution, hides a broken borrow.
import std/assertions
import winim/inc/[objbase, windef]
import nimvba/marshal

template caught(body: untyped): string =
  var message = ""
  try:
    discard body
    doAssert false, "expected a marshal error"
  except MarshalError as err:
    message = err.msg
  message

proc clear(v: var VARIANT) =
  doAssert VariantClear(addr v) == 0, "clear owned value"

block missingAndRejected:
  var input: VARIANT
  doAssert caught(borrow(cast[ptr VARIANT](nil))) == "missing worksheet value"
  for tag in [VT_DISPATCH, VT_UNKNOWN]:
    input.vt = VARTYPE(tag)
    doAssert caught(borrow(addr input)) == "a worksheet value cannot be an object"
  for tag in [VT_NULL, VT_DECIMAL, VT_UI8]:
    input.vt = VARTYPE(tag)
    doAssert caught(borrow(addr input)) == "the worksheet value is not a supported type"
  input.vt = VT_ARRAY or VT_VARIANT
  doAssert caught(borrow(addr input)) == "missing worksheet array"
  input.vt = VT_BYREF or VT_R8
  doAssert caught(borrow(addr input)) == "missing worksheet value"
  var bounds = [
    SAFEARRAYBOUND(cElements: 1), SAFEARRAYBOUND(cElements: 1),
    SAFEARRAYBOUND(cElements: 1)]
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = SafeArrayCreate(VT_VARIANT, 3, addr bounds[0])
  doAssert input.parray != nil, "3-D setup"
  doAssert caught(borrow(addr input)) == "the worksheet array has 3 dimensions"
  doAssert input.parray.cLocks == 0
  clear(input)

block locks:
  var bounds = [SAFEARRAYBOUND(cElements: 2, lLbound: -2),
    SAFEARRAYBOUND(cElements: 3, lLbound: 7)]
  var input: VARIANT
  input.vt = VT_ARRAY or VT_VARIANT
  input.parray = SafeArrayCreate(VT_VARIANT, 2, addr bounds[0])
  doAssert input.parray != nil, "rectangle setup"
  block:
    var outer = borrow(addr input)
    doAssert input.parray.cLocks == 1
    block:
      var inner = borrow(addr input)
      doAssert input.parray.cLocks == 2, "nested borrow"
    doAssert input.parray.cLocks == 1
  doAssert input.parray.cLocks == 0, "unlocked after the view dies"
  clear(input)

block byRefArray:
  var owned: VARIANT
  var one = [SAFEARRAYBOUND(cElements: 1, lLbound: 4)]
  owned.vt = VT_ARRAY or VT_R8
  owned.parray = SafeArrayCreate(VT_R8, 1, addr one[0])
  doAssert owned.parray != nil, "typed array"
  var input: VARIANT
  input.vt = VT_BYREF or VT_ARRAY or VT_R8
  input.pparray = addr owned.parray
  block:
    var view = borrow(addr input)
    doAssert owned.parray.cLocks == 1, "locked while borrowed"
  doAssert owned.parray.cLocks == 0
  clear(owned)
