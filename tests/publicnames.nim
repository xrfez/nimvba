## The names `import nimvba` keeps to the library, with one use of each. `publicsurface`
## expects every name undeclared and every use refused; `publiccontrol`, which imports the
## modules, expects the opposite, so a renamed name or a use that could never compile does
## not pass. `check` takes the name and whether its use compiles where the template is
## expanded.

template internalNames*(check: untyped) =
  # registry
  check ExportForm, compiles(default(ExportForm))
  check ValueShape, compiles(default(ValueShape))
  check ExportParam, compiles(default(ExportParam))
  check ExportInfo, compiles(default(ExportInfo))
  check signature, compiles(signature(default(ExportInfo)))
  check symbolFor, compiles(symbolFor(default(ExportInfo)))
  check vbaExports, compiles(vbaExports())
  check findVbaExport, compiles(findVbaExport(""))
  check addVbaExport, compiles(addVbaExport(default(ExportInfo)))
  # types
  check ExportType, compiles(default(ExportType))
  check ExportTypeInfo, compiles(default(ExportTypeInfo))
  check ExportTypes, compiles(ExportTypes.len)
  check vbaType, compiles(vbaType(default(ExportType)))
  check supportedTypes, compiles(supportedTypes())
  check exportTypeOf, compiles(exportTypeOf(default(NimTypeKind)))
  # hosts
  check VbaHost, compiles(default(VbaHost))
  check HostSpec, compiles(default(HostSpec))
  check spec, compiles(spec(vhAccess))
  # codegen
  check NimvbaVersion, compiles(NimvbaVersion.len)
  check vbaSignature, compiles(vbaSignature(default(ExportInfo)))
  check renderBas,
    compiles(renderBas("", [])) and compiles(renderBas("", [], host = vhWord))
  check renderManifest, compiles(renderManifest("", []))
  check writeVbaFiles, compiles(writeVbaFiles(newEmptyNode()))
  # excelnames
  check isExcelFunction, compiles(isExcelFunction(""))
  check isRefusedMacroName, compiles(isRefusedMacroName(""))
  # vbanames
  check moduleNameProblem, compiles(moduleNameProblem(""))
  check isVbaKeyword, compiles(isVbaKeyword(""))
  check exportNameProblem, compiles(exportNameProblem(default(ExportInfo), ""))
  when defined(windows):
    # abi
    check StatusOk, compiles(StatusOk + 0)
    check StatusBadArgument, compiles(StatusBadArgument + 0)
    check StatusRaised, compiles(StatusRaised + 0)
    check StatusDefect, compiles(StatusDefect + 0)
    check startNim, compiles(startNim())
    check readText, compiles(readText(nil, ""))
    check putResult, compiles(putResult(nil, 0'i32))
    check fail, compiles(fail(nil, 0'i32, "", ""))
    # marshal
    check MarshalError, compiles(default(MarshalError))
    check Borrow, compiles(default(Borrow))
    check Replacement, compiles(default(Replacement))
    check withBorrow, compiles(withBorrow(nil, view, (discard view)))
    check numberAt,
      compiles(
        block:
          var b: Borrow
          discard numberAt(b, 0, 0)
      )
    check textAt,
      compiles(
        block:
          var b: Borrow
          discard textAt(b, 0, 0)
      )
    check boolAt,
      compiles(
        block:
          var b: Borrow
          discard boolAt(b, 0, 0)
      )
    check cellAt,
      compiles(
        block:
          var b: Borrow
          discard cellAt(b, 0, 0)
      )
    check decodeUtf16,
      compiles(
        block:
          var s: string
          discard decodeUtf16(default(BSTR), s)
      )
    check toBstr, compiles(toBstr("", true))
    check read, compiles(read[int32](nil))
    check write, compiles(write[int32](nil, 1'i32))
    check mapCells,
      compiles(
        mapCells(
          nil,
          nil,
          proc(c: Cell): Cell =
            c,
        )
      )
    check mapNumbers,
      compiles(
        mapNumbers(
          nil,
          nil,
          proc(x: float64): float64 =
            x,
        )
      )
    check prepare, compiles(prepare[seq[int32]](nil, @[1'i32]))
    check commit,
      compiles(
        block:
          var r: Replacement
          commit(r)
      )
    check replace, compiles(replace[seq[int32]](nil, @[1'i32]))
    check ExcelValueError,
      compiles(
        block:
          static:
            doAssert ExcelValueError == errValue
      )
    check ExcelNumError,
      compiles(
        block:
          static:
            doAssert ExcelNumError == errNum
      )
    # winim, which the stubs use for the VBA side's values
    check VARIANT, compiles(default(VARIANT))
