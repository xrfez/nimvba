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
    program*: string        ## Program name used in messages.
    fileNoun*: string       ## The host's term for the file containing the module.
    folderExpr*: string     ## VBA expression for the folder. Not placed in a string literal.
    locationAdvice*: string ## Instructions for an unusable folder. Empty uses save advice.
    canHaveWebPath*: bool   ## Whether the folder can be a web address. False omits OneDrive lookup.
    worksheet*: bool        ## Range adaptation, worksheet helpers and the Excel module header.
    fixedFile*: bool        ## Shorter name may help; APPDATA may be too long; restart.

const
  ExcelHost = HostSpec(program: "Excel", fileNoun: "workbook",
    folderExpr: "ThisWorkbook.Path", canHaveWebPath: true,
    worksheet: true)  ## Excel workbook lookup.
  WordHost = HostSpec(program: "Word", fileNoun: "document or template",
    folderExpr: "MacroContainer.Path", canHaveWebPath: true,
    worksheet: false) ## Word document or template lookup.

  AccessHost = HostSpec(program: "Access", fileNoun: "database", folderExpr: "CodeProject.Path",
    locationAdvice: "use the local database folder")
  PowerPointHost = HostSpec(program: "PowerPoint", fileNoun: "active presentation",
    folderExpr: "ActivePresentation.Path", canHaveWebPath: true,
    locationAdvice: "save the active presentation beside it in a local folder")
  OutlookHost = HostSpec(program: "Outlook", fileNoun: "VbaProject.otm",
    folderExpr: "Environ$(\"APPDATA\") & \"\\Microsoft\\Outlook\"",
    locationAdvice: "put it beside VbaProject.otm in the local Outlook profile folder",
    fixedFile: true)

  HostSpecs: array[vhExcel..vhOutlook, HostSpec] =
    [ExcelHost, WordHost, AccessHost, PowerPointHost, OutlookHost]

func spec*(host: VbaHost): HostSpec {.raises: [ValueError].} =
  ## Returns the metadata for a built host. Raises ValueError for a reserved host.
  case host
  of vhOther: raise newException(ValueError, "cannot render a VBA module for " & $host)
  else: HostSpecs[host]

func headerLabel*(spec: HostSpec): string =
  ## The host clause `renderBas` writes after the DLL name. Empty for a worksheet host.
  if spec.worksheet: "" else: ", for " & spec.program

func parseHost*(name: string): VbaHost =
  ## Returns the host of a build or manifest. Raises ValueError for unsupported names.
  for host in low(HostSpecs)..high(HostSpecs):
    if name == $host:
      return host
  raise newException(ValueError, name & ", expected excel, word, access, powerpoint or outlook")
