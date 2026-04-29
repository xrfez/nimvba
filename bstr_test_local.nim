import winim/com
proc test*() =
  let ws = +$"hello"
  let b: BSTR = SysAllocString(&ws)
  echo cast[int](b)
test()
