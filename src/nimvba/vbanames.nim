## nimvba/vbanames — which names the generated VBA module can hold.
##
## VBA ignores case, so every comparison here does too. A DLL's base name is the module's
## name; export and parameter names appear in the module as written.

import std/strutils
import nimvba/registry

const
  MaxModuleName = 31 ## VBA's limit for a module name
  MaxName = 250      ## VBA's limit is 255; `nvs_` and `nvc_` prefix an export's name

  # Reserved as any identifier: statements, type names, operators, and the VBA functions
  # that are statements too (`mid`) or that a public name hides in a way the module cannot
  # compile (`rnd`, `spc`, `tab` and the rest of the math functions beside `abs`).
  Keywords = [
    "abs", "addressof", "alias", "and", "any", "append", "array", "as", "atn", "attribute",
    "base", "binary", "boolean", "byref", "byte", "byval", "call", "case", "cbool", "cbyte",
    "ccur", "cdate", "cdbl", "cdec", "cdecl", "cint", "circle", "clng", "clnglng", "clngptr",
    "close", "const", "cos", "csng", "cstr", "currency", "cvar", "cverr", "date", "debug",
    "decimal", "declare", "defbool", "defbyte", "defcur", "defdate", "defdbl", "defdec",
    "defint", "deflng", "deflnglng", "deflngptr", "defobj", "defsng", "defstr", "defvar",
    "dim", "do", "doevents", "double", "each", "else", "elseif", "empty", "end", "endif",
    "enum", "eqv", "erase", "error", "event", "exit", "exp", "false", "fix", "for", "friend",
    "function", "get", "global", "gosub", "goto", "if", "imp", "implements", "in", "input",
    "inputb", "int", "integer", "is", "lbound", "len", "lenb", "let", "lib", "like", "line",
    "lock", "log", "long", "longlong", "longptr", "loop", "lset", "me", "mid", "midb", "mod",
    "new", "next", "not", "nothing", "null", "object", "on", "open", "option", "optional",
    "or", "paramarray", "preserve", "print", "private", "property", "pset", "ptrsafe",
    "public", "put", "raiseevent", "redim", "rem", "resume", "return", "rnd", "rset",
    "scale", "seek", "select", "set", "sgn", "shared", "sin", "single", "spc", "sqr",
    "static", "step", "stop", "string", "sub", "tab", "tan", "then", "to", "true", "type",
    "typeof", "ubound", "unlock", "until", "variant", "wend", "while", "with", "withevents",
    "write", "xor"]

  # Used inside a wrapper, where a parameter of the same name would hide them.
  WrapperNames = ["bind", "err", "fail", "isobject", "needsvariable", "rangevalues",
    "ready", "strptr"]

  # The rest of the module's own procedures and the VBA and Excel names they use: an
  # export of the same name would hide them from the module.
  ModuleNames = ["application", "chr", "chrw", "cstr", "echoproblem", "environ",
    "freelibrary", "getfileattributesw", "getlongpathnamew", "getmodulefilenamew",
    "getmodulehandlew", "getprocaddress", "instr", "instrrev", "isarray", "islist", "join",
    "lcase", "left", "loadlibraryw", "loadtext", "locationtext", "missingtext", "msgbox",
    "onedrivedll", "othercopytext", "range", "right", "samefile", "sametable", "split",
    "staletext", "strcomp", "thisworkbook", "typename", "urldecode", "vartype",
    "vbbinarycompare", "vbcrlf", "vbinformation", "vbnullchar", "vbstring", "vbtextcompare"]

func isIdentifier(s: string): bool =
  s.len > 0 and s[0] in Letters and s.allCharsInSet(IdentChars)

func columnNumber(column: string): int =
  ## Excel's 1-based column: `A` is 1, `Z` is 26, `XFD` is 16384.
  for c in column:
    result = result * 26 + (ord(c) - ord('A') + 1)

func isCellReference(s: string): bool =
  ## Whether Excel reads `s` as a cell: column 1 to 16384 and row 1 to 1048576, or `R1C1`
  ## notation. `XFD1048576` is the last cell. `XFE1` and `A1048577` are not cells; `ABC1` is.
  let u = s.toUpperAscii
  var i = 0
  while i < u.len and u[i] in {'A' .. 'Z'}:
    inc i
  let row = u.substr(i)
  if i in 1 .. 3 and row.len in 1 .. 9 and row.allCharsInSet(Digits):
    if columnNumber(u.substr(0, i - 1)) in 1 .. 16_384 and parseInt(row) in 1 .. 1_048_576:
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
  elif lower in Keywords:
    "is a VBA keyword"
  elif isCellReference(name):
    "is a cell reference in Excel"
  elif lower.startsWith("nv_") or lower.startsWith("nvc_") or
      lower.startsWith("nvs_") or lower.startsWith("nvl_"):
    "starts like a name the generated module declares"
  elif cmpIgnoreCase(name, module) == 0:
    "is the name of the module itself"
  elif lower in [module.toLowerAscii & "_put", module.toLowerAscii & "_unload",
      module.toLowerAscii & "_selfcheck"]:
    "is the name of a procedure the module generates"
  else:
    ""

func moduleNameProblem*(module: string): string =
  ## Why a DLL of base name `module` gets no VBA module of that name, "" when it does.
  if not isIdentifier(module) or module.len > MaxModuleName:
    "the DLL name '" & module & "' (from -o) is not a VBA module name: a letter first, " &
      "then letters, digits and underscores, at most " & $MaxModuleName & " characters"
  elif module.toLowerAscii in Keywords:
    "the DLL name '" & module & "' (from -o) is a VBA keyword and cannot name the module"
  else:
    ""

func exportNameProblem*(e: ExportInfo; module: string): string =
  ## Why the export cannot appear in the module `module`, "" when it can: a name of the
  ## export or of a parameter, two parameters VBA reads as one, or an `Optional` parameter
  ## before a required one.
  var why = problem(e.name, module)
  if why.len == 0 and e.name.toLowerAscii in WrapperNames:
    why = "is the name of a procedure or value the generated module uses"
  if why.len == 0 and e.name.toLowerAscii in ModuleNames:
    why = "is the name of a procedure or value the generated module uses"
  if why.len > 0:
    return "'" & e.name & "' " & why & "; rename the proc"
  var optional = ""
  for i, p in e.params:
    why = problem(p.name, module)
    if why.len == 0 and p.name.toLowerAscii in WrapperNames:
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
      return "parameter '" & p.name & "' has no default but follows '" & optional &
        "', which has one: VBA allows no required parameter after an Optional one"
