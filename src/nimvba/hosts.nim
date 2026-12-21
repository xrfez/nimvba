## Host metadata for generated VBA modules.

type
  VbaHost* = enum
    ## The VBA program targeted by a generated module.
    vhExcel = "excel"
    vhWord = "word"
    vhAccess = "access"
    vhPowerPoint = "powerpoint"
    vhOutlook = "outlook"
    vhOther = "other"

  HostSpec* = object
    ## The names and folder lookup used to render a host's module.
    program*: string      ## Program name used in messages.
    fileNoun*: string     ## The host's term for the file containing the module.
    folderExpr*: string   ## VBA expression for the folder containing the code.
    canHaveWebPath*: bool ## Whether the folder can be a web address. False omits OneDrive lookup.
    worksheet*: bool      ## Range adaptation, worksheet helpers and the Excel module header.

const
  ExcelHost* = HostSpec(program: "Excel", fileNoun: "workbook",
    folderExpr: "ThisWorkbook.Path", canHaveWebPath: true,
    worksheet: true)  ## Excel workbook lookup.
  WordHost* = HostSpec(program: "Word", fileNoun: "document or template",
    folderExpr: "MacroContainer.Path", canHaveWebPath: true,
    worksheet: false) ## Word document or template lookup.

func spec*(host: VbaHost): HostSpec {.raises: [ValueError].} =
  ## Returns the metadata for a built host. Raises ValueError for a reserved host.
  case host
  of vhExcel: ExcelHost
  of vhWord: WordHost
  else: raise newException(ValueError, "cannot render a VBA module for " & $host)

func headerLabel*(spec: HostSpec): string =
  ## The host clause `renderBas` writes after the DLL name. Empty for a worksheet host.
  if spec.worksheet: "" else: ", for " & spec.program

func parseHost*(name: string): VbaHost =
  ## Returns the host of a build or manifest. Raises ValueError for unsupported names.
  case name
  of "excel": vhExcel
  of "word": vhWord
  else: raise newException(ValueError, name & ", expected excel or word")
