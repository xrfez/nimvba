## nimvba/vbanames — which names the generated VBA module can hold.
##
## VBA ignores case, so every comparison here does too. A DLL's base name is the module's
## name; export and parameter names appear in the module as written.

import std/[sequtils, strutils]
import nimvba/[hosts, registry]

const
  MaxModuleName = 31 ## VBA's limit for a module name
  MaxName = 250 ## VBA's limit is 255; `nvs_` and `nvc_` prefix an export's name

  # What Excel for Microsoft 365 (64-bit) rejected as a variable, parameter and procedure
  # name in December 2026. A word it accepted there is not a keyword. `vb_name` is covered
  # by the `vb_` rule of `isVbaKeyword`.
  Keywords = [
    "abs", "addressof", "and", "any", "array", "as", "attribute", "boolean", "byref",
    "byte", "byval", "call", "case", "cbool", "cbyte", "ccur", "cdate", "cdbl", "cdec",
    "cdecl", "cint", "circle", "clng", "clnglng", "clngptr", "close", "const", "csng",
    "cstr", "currency", "cvar", "cverr", "date", "debug", "decimal", "declare",
    "defbool", "defbyte", "defcur", "defdate", "defdbl", "defdec", "defint", "deflng",
    "deflnglng", "deflngptr", "defobj", "defsng", "defstr", "defvar", "dim", "do",
    "doevents", "double", "each", "else", "elseif", "empty", "end", "endif", "enum",
    "eqv", "erase", "event", "exit", "false", "fix", "for", "friend", "function", "get",
    "global", "gosub", "goto", "if", "imp", "implements", "in", "input", "inputb",
    "int", "integer", "is", "lbound", "len", "lenb", "let", "like", "lineinput",
    "local", "lock", "long", "longlong", "longptr", "loop", "lset", "me", "mod", "new",
    "next", "not", "nothing", "null", "on", "open", "option", "optional", "or",
    "paramarray", "preserve", "print", "private", "pset", "public", "put", "raiseevent",
    "redim", "rem", "resume", "return", "rset", "scale", "seek", "select", "set", "sgn",
    "shared", "single", "spc", "static", "stop", "string", "sub", "tab", "then", "to",
    "true", "type", "typeof", "ubound", "unlock", "until", "variant", "wend", "while",
    "with", "withevents", "write", "xor",
  ]

  # Refused for an export and a parameter. Used inside a wrapper, where a parameter of the
  # same name would hide them.
  # `application` and `typename` are how a function tells that a cell is calling it.
  # `mid`: Excel stops on it where the module calls Mid$ (the other words it uses work).
  WrapperNames = ["bind", "fail", "needsvariable", "rangevalues", "ready"]
  WrapperGlobals = ["err", "mid", "strptr"]
  WorksheetCaller = "application"
  ObjectCheck = "isobject"
  WorksheetWrapperGlobals = [WorksheetCaller, ObjectCheck, "typename"]

  # The rest of the generated procedures and the names they use. An export of the
  # same name would hide them from the module.
  ModuleNames = [
    "freelibrary", "getfileattributesw", "getmodulefilenamew", "getmodulehandlew",
    "getprocaddress", "islist", "loadlibraryw", "loadtext", "locationtext",
    "missingtext", "onedrivedll", "othercopytext", "staletext", "toolongtext",
    "urldecode",
  ]
  ModuleGlobals = ["chrw", "instr", "instrrev", "left", "vbnullchar"]
  WorksheetModuleGlobals = ["isarray", "range"]
  FolderPathGlobals = ["right", "strcomp", "vbtextcompare"] # web or author-supplied
  WebPathGlobals = ["lcase", "split"]

  # A module of this name shadows the host global Bind calls. Refused as the DLL's
  # base name, in any letter case.
  FolderObjects =
    ["thisworkbook", "macrocontainer", "codeproject", "activepresentation", "environ"]

func isIdentifier(s: string): bool =
  s.len > 0 and s[0] in Letters and s.allCharsInSet(IdentChars)

func columnNumber(column: string): int =
  ## Excel's 1-based column: `A` is 1, `Z` is 26, `XFD` is 16384.
  for c in column:
    result = result * 26 + (ord(c) - ord('A') + 1)

func isVbaKeyword*(name: string): bool =
  ## Whether `name`, in any letter case, is a VBA keyword to this library: a word
  ## that Excel for Microsoft 365 (64-bit) rejected as an identifier in December 2026, or a
  ## name beginning `VB_`, as VBA's attribute names do.
  let lower = name.toLowerAscii
  lower in Keywords or lower.startsWith("vb_")

func isCellReference(s: string): bool =
  ## Whether Excel reads `s` as a cell: column 1 to 16384 and row 1 to 1048576, or `R1C1`
  ## notation. `XFD1048576` is the last cell. `XFE1` and `A1048577` are not cells; `ABC1` is.
  let u = s.toUpperAscii
  var i = 0
  while i < u.len and u[i] in {'A' .. 'Z'}:
    inc i
  let row = u.substr(i)
  if i in 1 .. 3 and row.len in 1 .. 9 and row.allCharsInSet(Digits):
    if columnNumber(u.substr(0, i - 1)) in 1 .. 16_384 and
        parseInt(row) in 1 .. 1_048_576:
      return true
  if u.len > 2 and u[0] == 'R':
    let c = u.find('C')
    if c > 0:
      let numbers = u.substr(1, c - 1) & u.substr(c + 1)
      return numbers.len > 0 and numbers.allCharsInSet(Digits)

func problem(name, module: string): string =
  ## Why `name` cannot name anything in the module, "" when it can.
  let lower = name.toLowerAscii
  if not isIdentifier(name):
    "is not a VBA identifier (a letter first, then letters, digits and underscores)"
  elif name.len > MaxName:
    "is longer than VBA allows"
  elif isVbaKeyword(name):
    "is a VBA keyword"
  elif isCellReference(name):
    "is a cell reference in Excel"
  elif lower.startsWith("nv_") or lower.startsWith("nvc_") or lower.startsWith("nvs_") or
      lower.startsWith("nvl_"):
    "starts like a name the generated module declares"
  elif cmpIgnoreCase(name, module) == 0:
    "is the name of the module itself"
  elif lower in [
    module.toLowerAscii & "_put",
    module.toLowerAscii & "_unload",
    module.toLowerAscii & "_selfcheck",
  ]:
    "is the name of a procedure the module generates"
  else:
    ""

func usesVbaName(name: string, target: HostSpec, exports: openArray[ExportInfo]): bool =
  if name in WrapperGlobals or name in ModuleGlobals:
    true
  elif target.canHaveWebPath and name in WebPathGlobals:
    true
  elif (target.canHaveWebPath or target.suppliedFolder) and name in FolderPathGlobals:
    true
  elif target.worksheet:
    case name
    of WorksheetCaller:
      exports.anyIt(it.form == efFunction and not it.cell)
    of ObjectCheck:
      exports.anyIt(
        it.params.anyIt(it.writeBack or it.shape in {vsList, vsTable, vsCell})
      )
    else:
      name in WorksheetWrapperGlobals or name in WorksheetModuleGlobals
  else:
    false

func moduleNameProblem*(
    module: string, host = vhExcel, exports: openArray[ExportInfo] = []
): string =
  ## Why a DLL of base name `module` gets no VBA module of that name, "" when it does.
  ## Refuses a name that would shadow a VBA procedure or value used by this host's module.
  let lower = module.toLowerAscii
  if not isIdentifier(module) or module.len > MaxModuleName:
    "the DLL name '" & module & "' (from -o) is not a VBA module name: a letter first, " &
      "then letters, digits and underscores, at most " & $MaxModuleName & " characters"
  elif isVbaKeyword(module):
    "the DLL name '" & module & "' (from -o) is a VBA keyword and cannot name the module"
  elif lower in FolderObjects:
    "the DLL name '" & module &
      "' (from -o) is a host's folder object and cannot name the module"
  elif usesVbaName(lower, spec(host), exports):
    "the DLL name '" & module &
      "' (from -o) is the name of a procedure or value the generated module uses"
  else:
    ""

func exportNameProblem*(e: ExportInfo, module: string): string =
  ## Why the export cannot appear in the module `module`, "" when it can: a name of the
  ## export or of a parameter, two parameters VBA reads as one, or an `Optional` parameter
  ## before a required one.
  var why = problem(e.name, module)
  let name = e.name.toLowerAscii
  if why.len == 0 and (
    name in WrapperNames or name in WrapperGlobals or name in WorksheetWrapperGlobals or
    name in ModuleNames or name in ModuleGlobals or name in WorksheetModuleGlobals or
    name in FolderPathGlobals or name in WebPathGlobals or name in FolderObjects
  ):
    why = "is the name of a procedure or value the generated module uses"
  if why.len > 0:
    return "'" & e.name & "' " & why & "; rename the proc"
  var optional = ""
  for i, p in e.params:
    why = problem(p.name, module)
    let param = p.name.toLowerAscii
    if why.len == 0 and (
      param in WrapperNames or param in WrapperGlobals or
      param in WorksheetWrapperGlobals
    ):
      why = "is the name of a procedure or value the generated module uses"
    if why.len == 0 and cmpIgnoreCase(p.name, e.name) == 0:
      why = "is the same name as the proc to VBA"
    if why.len == 0:
      for q in e.params.toOpenArray(0, i - 1):
        if cmpIgnoreCase(p.name, q.name) == 0:
          why = "is the same name as parameter '" & q.name & "' to VBA"
    if why.len > 0:
      return "parameter '" & p.name & "' " & why & "; rename it"
    if p.default.len > 0:
      optional = p.name
    elif optional.len > 0:
      return
        "parameter '" & p.name & "' has no default but follows '" & optional &
        "', which has one: VBA allows no required parameter after an Optional one"
