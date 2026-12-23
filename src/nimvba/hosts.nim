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

  HostSpec* = object ## The names and folder lookup used to render a host's module.
    program*: string ## Program name used in messages.
    fileNoun*: string ## The host file or the folder specified by the author.
    folderExpr*: string ## VBA expression for the folder. Not placed in a string literal.
    locationAdvice*: string ## Advice for an unusable host path. Empty uses save advice.
    canHaveWebPath*: bool
      ## Whether the folder can be a web address. False omits OneDrive lookup.
    worksheet*: bool ## Range adaptation, worksheet helpers and the Excel module header.
    fixedFile*: bool
      ## True selects the fixed-file texts: a shorter module name may help, the APPDATA
      ## folder may be too long by itself, restart the program.
    suppliedFolder*: bool
      ## The author sets the private folder variable with `<Name>_Use`.

const
  ExcelHost = HostSpec(
    program: "Excel",
    fileNoun: "workbook",
    folderExpr: "ThisWorkbook.Path",
    canHaveWebPath: true,
    worksheet: true,
  ) ## Excel workbook lookup.
  WordHost = HostSpec(
    program: "Word",
    fileNoun: "document or template",
    folderExpr: "MacroContainer.Path",
    canHaveWebPath: true,
    worksheet: false,
  ) ## Word document or template lookup.

  AccessHost = HostSpec(
    program: "Access",
    fileNoun: "database",
    folderExpr: "CodeProject.Path",
    locationAdvice: "use the local database folder",
  )
  PowerPointHost = HostSpec(
    program: "PowerPoint",
    fileNoun: "active presentation",
    folderExpr: "ActivePresentation.Path",
    canHaveWebPath: true,
    locationAdvice: "save the active presentation beside it in a local folder",
  )
  OutlookHost = HostSpec(
    program: "Outlook",
    fileNoun: "VbaProject.otm",
    folderExpr: "Environ$(\"APPDATA\") & \"\\Microsoft\\Outlook\"",
    locationAdvice: "put it beside VbaProject.otm in the local Outlook profile folder",
    fixedFile: true,
  )

  OtherHost = HostSpec(
    program: "this program",
    fileNoun: "specified folder",
    folderExpr: "nvs_folder",
    suppliedFolder: true,
  )

  HostSpecs: array[VbaHost, HostSpec] =
    [ExcelHost, WordHost, AccessHost, PowerPointHost, OutlookHost, OtherHost]

func spec*(host: VbaHost): HostSpec {.raises: [].} =
  ## Returns the metadata for a build, including the author-supplied folder for `vhOther`.
  HostSpecs[host]

func headerLabel*(spec: HostSpec): string =
  ## The host clause `renderBas` writes after the DLL name. Empty for a worksheet host.
  if spec.worksheet:
    ""
  else:
    ", for " & spec.program

func parseHost*(name: string): VbaHost =
  ## Returns the host of a build or manifest. Raises ValueError for unsupported names.
  for host in VbaHost:
    if name == $host:
      return host
  raise newException(
    ValueError, name & ", expected excel, word, access, powerpoint, outlook or other"
  )
