## Runs one nimvbacheck command in a child process of the tool itself, so that the process
## that reports never loads the DLL. The child writes its JSON object to an inherited file;
## its standard output and error go to a second one. Both are temporary files that Windows
## deletes when their last handle closes, so whatever the DLL does in the child (a crash
## anywhere, `quit`, `TerminateProcess`, a hang, printing) the parent can still report it.
## The child is in a job with `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`: this process's death,
## by any means, ends the child and so frees those files.

import std/[os, strutils, widestrs]
from std/unicode import validateUtf8
import winim/inc/[windef, winbase]

const
  outputLimit* = 2000                   ## how many bytes of the child's own output are kept
  jobObjectExtendedLimitInformation = 9 ## the class that carries KILL_ON_JOB_CLOSE

type ChildEnd* = object
  ## How a child ended.
  started*: bool  ## false when the child could not be started; `error` says why
  error*: DWORD   ## `GetLastError` when it was not started
  timedOut*: bool ## it was stopped at the time limit
  code*: uint32   ## its exit code (an NTSTATUS is above 0x7FFFFFFF)
  text*: string   ## what it wrote to the result file
  output*: string ## what it printed, its first `outputLimit` bytes, as valid UTF-8

proc scratchFile(): HANDLE =
  ## An inheritable temporary file that Windows deletes when its last handle closes.
  var dir, name: array[MAX_PATH + 1, WCHAR]
  var prefix = [WCHAR('n'), WCHAR('v'), WCHAR('c'), WCHAR(0)]
  if GetTempPathW(MAX_PATH, addr dir[0]) == 0 or
      GetTempFileNameW(addr dir[0], addr prefix[0], 0, addr name[0]) == 0:
    return INVALID_HANDLE_VALUE
  var sa = SECURITY_ATTRIBUTES(nLength: DWORD(sizeof(SECURITY_ATTRIBUTES)), bInheritHandle: TRUE)
  CreateFileW(addr name[0], GENERIC_READ or GENERIC_WRITE,
    FILE_SHARE_READ or FILE_SHARE_WRITE or FILE_SHARE_DELETE, addr sa, CREATE_ALWAYS,
    FILE_ATTRIBUTE_TEMPORARY or FILE_FLAG_DELETE_ON_CLOSE, 0)

proc readAll(h: HANDLE; limit = int.high): string =
  ## The file's content from its start, at most `limit` bytes.
  var size: LARGE_INTEGER
  if GetFileSizeEx(h, addr size) == 0 or
      SetFilePointer(h, 0, nil, FILE_BEGIN) == INVALID_SET_FILE_POINTER:
    return ""
  result = newString(min(int(size.QuadPart), limit))
  var at = 0
  var got: DWORD = 0
  while at < result.len and ReadFile(h, addr result[at], DWORD(min(result.len - at, 1 shl 30)),
      addr got, nil) != 0 and got > 0:
    at += int(got)
  result.setLen(at)

proc argumentTail(): string =
  ## This process's command line after the program name, exactly as it arrived.
  let line = $cast[WideCString](GetCommandLineW())
  var i = 0
  if line.len > 0 and line[0] == '"':
    i = line.find('"', 1) + 1
    if i == 0:
      i = line.len
  else:
    while i < line.len and line[i] notin {' ', '\t'}:
      inc i
  line[i .. ^1]

proc noInherit(handles: openArray[HANDLE]) =
  ## Keeps `handles` out of every process this one starts.
  for h in handles:
    discard SetHandleInformation(h, HANDLE_FLAG_INHERIT, 0)

proc runChild*(seconds: int): ChildEnd =
  ## Runs this program again as `<program> --child <handle> <this command line's arguments>`
  ## and waits at most `seconds` for it; a child still running then is stopped. The child
  ## starts suspended, is assigned to a job with `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`, then
  ## resumes, so this process's death ends it. Windows is asked to show no error dialog
  ## for the child's crash.
  discard SetErrorMode(SEM_FAILCRITICALERRORS or SEM_NOGPFAULTERRORBOX)
  # This process's own output is not the child's: a process the DLL leaves running must
  # not hold it open after this one has printed.
  noInherit([GetStdHandle(STD_OUTPUT_HANDLE), GetStdHandle(STD_ERROR_HANDLE)])
  let res = scratchFile()
  let outp = scratchFile()
  var job: HANDLE = 0
  try:
    var si = STARTUPINFOW(cb: DWORD(sizeof(STARTUPINFOW)), dwFlags: STARTF_USESTDHANDLES,
      hStdInput: GetStdHandle(STD_INPUT_HANDLE), hStdOutput: outp, hStdError: outp)
    var pi: PROCESS_INFORMATION
    let cmd = newWideCString(quoteShellWindows(getAppFilename()) & " --child " & $res &
      argumentTail())
    if res == INVALID_HANDLE_VALUE or outp == INVALID_HANDLE_VALUE:
      return ChildEnd(error: GetLastError())
    job = CreateJobObjectW(nil, nil)
    var limits: JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    if job == 0 or SetInformationJobObject(job, jobObjectExtendedLimitInformation, addr limits,
        DWORD(sizeof(limits))) == 0:
      let err = GetLastError()
      if job != 0:
        discard CloseHandle(job)
      return ChildEnd(error: err)
    if CreateProcessW(nil, cast[LPWSTR](toWideCString(cmd)), nil, nil, TRUE,
        CREATE_SUSPENDED, nil, nil, addr si, addr pi) == 0 or
        AssignProcessToJobObject(job, pi.hProcess) == 0 or ResumeThread(pi.hThread) == -1:
      let err = GetLastError()
      if pi.hProcess != 0:
        discard TerminateProcess(pi.hProcess, 1)
        discard CloseHandle(pi.hThread)
        discard CloseHandle(pi.hProcess)
      discard CloseHandle(job)
      return ChildEnd(error: err)
    # `job` stays open until this process ends. Closing it would kill the child.
    result = ChildEnd(started: true)
    if WaitForSingleObject(pi.hProcess, DWORD(seconds * 1000)) != WAIT_OBJECT_0:
      result.timedOut = true
      discard TerminateProcess(pi.hProcess, 1)
      discard WaitForSingleObject(pi.hProcess, 5000)
    var code: DWORD = 0 # signed in winim
    discard GetExitCodeProcess(pi.hProcess, addr code)
    result.code = cast[uint32](code)
    discard CloseHandle(pi.hThread)
    discard CloseHandle(pi.hProcess)
    result.text = readAll(res)
    result.output = readAll(outp, outputLimit)
    var bad = validateUtf8(result.output)
    while bad >= 0:
      result.output[bad] = '?'
      bad = validateUtf8(result.output)
  finally:
    for h in [res, outp]:
      if h != INVALID_HANDLE_VALUE:
        discard CloseHandle(h)

proc childHandle*(text: string): HANDLE =
  ## The result file a parent passed as `--child <handle>`, or `INVALID_HANDLE_VALUE` when
  ## `text` is not an empty disk file of this process (a standard handle is not one).
  var n = 0
  try:
    n = parseInt(text)
  except ValueError:
    return INVALID_HANDLE_VALUE
  let h = HANDLE(n)
  var size: LARGE_INTEGER
  if h in [GetStdHandle(STD_INPUT_HANDLE), GetStdHandle(STD_OUTPUT_HANDLE),
      GetStdHandle(STD_ERROR_HANDLE)] or GetFileType(h) != FILE_TYPE_DISK or
      GetFileSizeEx(h, addr size) == 0 or size.QuadPart != 0:
    INVALID_HANDLE_VALUE
  else:
    h

proc keepToSelf*(h: HANDLE) =
  ## Makes the result file `h` and this child's standard output and error non-inheritable:
  ## a process the DLL starts (Wine's debugger after a crash) cannot keep the temporary
  ## files alive after the child has ended.
  noInherit([h, GetStdHandle(STD_OUTPUT_HANDLE), GetStdHandle(STD_ERROR_HANDLE)])

proc writeResult*(h: HANDLE; text: string) =
  ## Writes the child's JSON object to the parent's result file.
  var at = 0
  var wrote: DWORD = 0
  while at < text.len and WriteFile(h, addr text[at], DWORD(min(text.len - at, 1 shl 30)),
      addr wrote, nil) != 0 and wrote > 0:
    at += int(wrote)

func exitText*(code: uint32): string =
  ## An exit code as a reader knows it: decimal, or hex for an NTSTATUS.
  let hex = "0x" & toHex(code, 8)
  case code
  of 0xC0000005'u32: hex & " (access violation)"
  of 0xC00000FD'u32: hex & " (stack overflow)"
  of 0xC0000094'u32: hex & " (integer divide by zero)"
  else: (if code < 0x10000: $code else: hex)
