## nimvba/builtins — the two exports every nimvba DLL carries for its self-check.
##
## `nimvba_about` and `nimvba_echo` have fixed names, not `<name>_<hash8>`, and the one stub
## shape `int32 __stdcall (<arguments>, VARIANT *result)`. They are compiled once, with this
## module, however many modules of the DLL export, and they are not in the export list, the
## manifest or the VBA module. A library build is a compile error here when one of the six
## checks `-d:danger` removes is off, the same guard as every other export, so a DLL whose
## only exports are these cannot be built with a check off either. `-d:release` keeps them.

{.used.} # imported for its procs and the checks guard, not for a name

import std/macros

const guardedChecks = ["overflowChecks", "boundChecks", "rangeChecks", "objChecks",
  "fieldChecks", "assertions"] # the checks `-d:danger` removes

macro checksGuard(procName: static[string]): untyped {.used.} =
  # The guard every exported stub emits, evaluated in this module so a switch or a config
  # file is seen. A `{.push.}` in the caller's module does not reach these procs.
  if appType == "lib":
    result = nnkWhenStmt.newTree()
    for check in guardedChecks:
      let message = procName & ": " & check & " is off at this proc, " &
        "so a bug it would catch gives a wrong result or ends Excel instead of status 3; an " &
        "exported proc of a DLL needs overflowChecks, boundChecks, rangeChecks, objChecks, " &
        "fieldChecks and assertions on (-d:release keeps them; -d:danger, --checks:off or a " &
        "{.push.} above the proc turns them off)"
      result.add nnkElifBranch.newTree(
        newCall(bindSym"not", newCall(bindSym"compileOption", newLit(check))),
        nnkPragma.newTree(newColonExpr(ident"error", newLit(message))))
  else:
    result = newEmptyNode()

when appType == "lib": checksGuard("nimvba_about, nimvba_echo")

when defined(windows) and appType == "lib":
  import winim/inc/objbase
  import nimvba/[abi, cell, codegen, marshal]

  const aboutText = "built " & CompileDate & " " & CompileTime & ", nimvba " & NimvbaVersion &
    ", Nim " & NimVersion & ", " & (when defined(release): "release" else: "debug")

  proc nimvbaAbout(output: ptr VARIANT): int32 {.exportc: "nimvba_about", dynlib, stdcall,
      raises: [].} =
    ## `result` gets the text `built <date> <time>, nimvba <version>, Nim <version>,
    ## <debug|release>`: when and how this DLL was built.
    let started = startNim()
    if output == nil:
      return StatusBadArgument
    if not started:
      return fail(output, StatusDefect, "nimvba_about", "called while the library is starting")
    try:
      write[string](output, aboutText)
      result = StatusOk
    except CatchableError as e:
      result = fail(output, StatusRaised, "nimvba_about", e.msg)
    except Exception as e:
      result = fail(output, StatusDefect, "nimvba_about", e.msg)

  proc same(c: Cell): Cell = c

  proc nimvbaEcho(value, output: ptr VARIANT): int32 {.exportc: "nimvba_echo", dynlib,
      stdcall, raises: [].} =
    ## `result` gets an exact copy of `value`, cell by cell, in its shape: one value, or a
    ## fresh 1-based array of Variants with the same rows and columns. A value that cannot
    ## be a cell is status 1, `nimvba_echo: value: <message>`.
    let started = startNim()
    if output == nil:
      return StatusBadArgument
    if not started:
      return fail(output, StatusDefect, "nimvba_echo", "called while the library is starting")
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
