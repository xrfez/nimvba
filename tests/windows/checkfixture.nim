## The DLL `tcheck` builds as `CheckLib.dll` and checks with `nimvbacheck`. Its manifest and
## modules are hand-written under fixtures/check/, so the stubs' symbols there follow these
## signatures: change one and its `<name>_<hash8>` there too.
import nimvba/exports

proc greet(name: string): string {.vbaExport.} =
  ## Greets a person by name.
  if name.len == 0:
    raise newException(ValueError, "name is empty")
  "héllo, " & name

proc addInts(a, b: int32): int32 {.vbaExport.} =
  a + b

proc mix(a: int16, b: uint8, c: float32, d: int64, e: float64): float64 {.vbaExport.} =
  ## Every number kind at once; the fifth argument goes on the stack. The manifest gives `e`
  ## the default 0.5 (the export macro takes no defaults yet), so a call may omit it.
  float64(a) + float64(b) + float64(c) + float64(d) + e

proc isOn(flag: bool): bool {.vbaExport.} =
  flag

var touched = 0

proc touch() {.vbaExport.} =
  inc touched

# Lists, tables and `Cell` are not export types yet: these take the stub's C signature by
# hand (`VARIANT *` arguments, then `VARIANT *result`), so the checker's Variant arguments
# and results have a stub to reach. Like a generated stub, each starts the runtime first:
# the winim procs they call are loaded by it.
import std/[exitprocs, os, widestrs]
import winim/inc/[objbase, windef, winbase]
import nimvba/abi

proc setText(res: ptr VARIANT, text: string) =
  let w = newWideCString(text)
  res[].bstrVal = SysAllocString(cast[ptr OLECHAR](toWideCString(w)))
  res[].vt = VT_BSTR

proc echoCell(value, res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Returns its argument: a copy of the Variant.
  discard startNim()
  int32(VariantCopy(res, value))

proc cellText(v: ptr VARIANT): string =
  case v[].vt
  of VT_EMPTY:
    "Empty"
  of VT_R8:
    $v[].dblVal
  of VT_BSTR:
    $cast[WideCString](v[].bstrVal)
  of VT_BOOL:
    $(v[].boolVal != 0)
  of VT_ERROR:
    "Error " & $(v[].scode and 0xFFFF)
  else:
    "VT " & $v[].vt

proc addElement(text: var string, a: ptr SAFEARRAY, indices: openArray[LONG]) =
  var e: VARIANT
  discard SafeArrayGetElement(a, addr indices[0], addr e)
  text.add " " & cellText(addr e)
  discard VariantClear(addr e)

proc describe(value, res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## The shape and the elements of its argument as text, read by index: row by row for a
  ## table, so a transposed table shows.
  discard startNim()
  var text = ""
  if (value[].vt and VT_ARRAY) == 0:
    text = cellText(value)
  else:
    let a = value[].parray
    let dims = int(SafeArrayGetDim(a))
    var lower, upper: array[2, LONG]
    text = $dims & "-D ("
    for d in 0 ..< dims:
      discard SafeArrayGetLBound(a, UINT(d + 1), addr lower[d])
      discard SafeArrayGetUBound(a, UINT(d + 1), addr upper[d])
      text.add (if d > 0: ", " else: "") & $lower[d] & " to " & $upper[d]
    text.add "):"
    for r in lower[0] .. upper[0]:
      if dims == 1:
        text.addElement(a, [r])
      else:
        for c in lower[1] .. upper[1]:
          text.addElement(a, [r, c])
  setText(res, text)
  0

proc doubleTable(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## A 2 x 3 `Double()` array from (1, 1): row * 10 + column.
  discard startNim()
  var bounds =
    [SAFEARRAYBOUND(cElements: 2, lLbound: 1), SAFEARRAYBOUND(cElements: 3, lLbound: 1)]
  let a = SafeArrayCreate(VT_R8, 2, addr bounds[0])
  for r in 1 .. 2:
    for c in 1 .. 3:
      var indices = [LONG(r), LONG(c)]
      var d = float64(r * 10 + c)
      discard SafeArrayPutElement(a, addr indices[0], addr d)
  res[].parray = a
  res[].vt = VT_ARRAY or VT_R8
  0

proc boom(): int32 {.exportc, dynlib, stdcall.} =
  ## Writes through address 1: a real access violation, not a check the compiler deletes.
  {.emit: "*(volatile int*)(void*)1 = 1;".}
  0

proc raised(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Raises a C++-style SEH exception from kernelbase, outside the DLL's own code.
  discard startNim()
  RaiseException(0xE06D7363'i32, 0, 0, nil)
  0

proc oleCrash(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Status 0 with a bad BSTR: the checker's own read of the result faults inside oleaut32.
  discard startNim()
  res[].bstrVal = cast[BSTR](0x10)
  res[].vt = VT_BSTR
  0

proc quitPrinting(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Calls `quit(4)` after adding an exit proc that prints.
  discard startNim()
  addExitProc(
    proc() =
      echo "exit proc ran"
  )
  quit(4)

proc prints(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Prints on standard output, then returns 42.
  discard startNim()
  echo "noise from stub"
  res[].lVal = 42
  res[].vt = VT_I4
  0

proc badUtf8(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Writes invalid UTF-8 to standard output, then returns 2.
  discard startNim()
  var bytes = "ok\xff\xfe\x80 mid\xed\xa0\x80 end"
  var wrote: DWORD
  discard WriteFile(
    GetStdHandle(STD_OUTPUT_HANDLE), addr bytes[0], DWORD(bytes.len), addr wrote, nil
  )
  res[].lVal = 2
  res[].vt = VT_I4
  0

proc spawns(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Starts a suspended cmd.exe that inherits every inheritable handle of this process and
  ## leaves it running, as Wine's debugger does after a crash; returns its process id.
  discard startNim()
  var si = STARTUPINFOW(cb: DWORD(sizeof(STARTUPINFOW)))
  var pi: PROCESS_INFORMATION
  let cmd = newWideCString("cmd.exe")
  if CreateProcessW(
    nil,
    cast[LPWSTR](toWideCString(cmd)),
    nil,
    nil,
    TRUE,
    CREATE_SUSPENDED,
    nil,
    nil,
    addr si,
    addr pi,
  ) == 0:
    setText(res, "spawns: CreateProcessW failed")
    return 1
  discard CloseHandle(pi.hThread)
  discard CloseHandle(pi.hProcess)
  res[].lVal = int32(pi.dwProcessId)
  res[].vt = VT_I4
  0

proc hang(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Never returns.
  discard startNim()
  while true:
    Sleep(50)

proc waitForRelease(res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Signals that the tool's child reached the stub, then waits for the test to release it.
  discard startNim()
  let temp = getTempDir()
  writeFile(temp / "ready", "")
  while not fileExists(temp / "release"):
    Sleep(50)
  0

proc negate(values, res: ptr VARIANT): int32 {.exportc, dynlib, stdcall.} =
  ## Write-back: replaces a number with its negation.
  discard startNim()
  if values[].vt != VT_R8:
    setText(res, "negate: values is not a number")
    return 1
  values[].dblVal = -values[].dblVal
  0
