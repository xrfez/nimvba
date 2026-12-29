## A VBA module (`.bas`) read as text: the rules a module file must keep to import into
## the VBA editor (ASCII, CRLF line ends, every line under 1,024 characters), its
## `Attribute VB_Name`, its `Declare` statements (library, alias, each parameter and the
## return type), its public procedures with the argument counts they take, and the calls
## another module makes to them.
##
## This is a scanner, not a VBA parser. It joins ` _` line continuations, drops comments
## (`'` outside a string, and `Rem`), reads string literals as one token, so text inside a
## string or a comment is never taken for code, and splits statements at `:` and after
## `Then`/`Else`. A parameter or variable declared with a procedure's name hides it: in its
## procedure, or in the whole module when declared at module level. What it cannot see:
## - calls inside a `With` block (`.name ...`) and late-bound calls (`Application.Run
##   "name"`, `CallByName`, a call through an object variable);
## - a call written as `<Other>.<name>` where `<Other>` is not this module's name;
## - conditional compilation: both `#If` branches are read;
## - a comment continued with ` _` onto the next line, which is read as code;
## - a procedure of the calling module with the same name as one of this module's, which
##   is taken for this module's;
## - a line label that has the name of an export, and a jump to it, is read as a call
##   of that export with no arguments; give the label another name.

import std/[options, sequtils, strutils]
import ../../src/nimvba/hosts

type
  Logical* = object ## One logical line: continuations joined, the comment removed.
    line*: int ## the first physical line, from 1
    code*: string

  TokenKind* = enum
    ## What a `Token` is; it says how to read the token's `text`.
    tkWord ## an identifier or keyword, with its type suffix (`Left$`)
    tkText ## a string literal; `text` is its content with `""` undone
    tkNumber
    tkSymbol ## one character, or `:=`

  Token* = object ## One token of a logical line, as `tokens` cuts it.
    kind*: TokenKind
    text*: string ## as written; a string literal's content for `tkText`
    spaced*: bool ## white space comes before it

  Formal* = object
    ## One parameter of a `Declare`: `ByVal name As Type`, or `ByRef` when `byVal` is false.
    byVal*: bool
    name*, typ*: string

  Declare* = object
    ## `[Public|Private] Declare [PtrSafe] Function|Sub <name> Lib "<lib>" [Alias "<alias>"]`
    line*: int
    name*, lib*, alias*: string ## `alias` is "" when the statement has none
    params*: seq[Formal]
    returns*: string ## the type after the parameter list; "" when the statement has none

  SigParam* = object
    ## One parameter of a public procedure, for matching `name:=` arguments.
    name*: string
    optional*: bool ## `Optional` or `ParamArray`: it may be left out

  Signature* = object
    ## A public `Function`, `Sub` or `Declare` and the argument counts it takes.
    line*: int
    name*, text*: string ## `text`: the declaration as one line
    minArgs*: int ## the parameters before the first `Optional` or `ParamArray`
    maxArgs*: int ## every parameter; -1 with a `ParamArray`
    params*: seq[SigParam]

  Call* = object ## A call that names one of the watched procedures.
    line*: int
    name*: string
    qualified*: bool ## written `<Module>.<name>`
    args*: int
    argNames*: seq[string] ## one per argument; "" when it is positional

  Problem* = object ## A broken file rule (`formatProblems`).
    line*: int ## the physical line, from 1: for line ends, the first one that breaks
    message*: string ## a whole sentence naming the file

const maxLine = 1023 ## the longest line the VBA editor imports
const typeSuffixes = {'$', '%', '!', '#', '@'}
  # in a word's token; `&` and `^` are symbols
const typeSuffixTokens = {'$', '%', '&', '!', '#', '@', '^'}
  # a token between a Declare name and Lib

func isContinued(code: string): bool =
  ## Ends with a line-continuation ` _`.
  let s = code.strip(leading = false)
  s == "_" or (s.len >= 2 and s[^1] == '_' and s[^2] in {' ', '\t'})

func withoutComment(line: string): string =
  ## `line` up to a `'` that is not inside a string.
  var quoted = false
  for i, c in line:
    if c == '"':
      quoted = not quoted
    elif c == '\'' and not quoted:
      return line[0 ..< i]
  line

iterator logicalLines*(data: string): Logical =
  ## The module's logical lines, LF or CRLF line ends alike.
  var pending = Logical()
  var joining = false
  var n = 0
  for raw in data.split('\n'):
    inc n
    let code = withoutComment(raw.strip(leading = false, chars = {'\r'}))
    if not joining:
      pending = Logical(line: n)
    if code.isContinued:
      pending.code.add code.strip(leading = false)[0 ..< ^1] & " "
      joining = true
    else:
      pending.code.add code
      joining = false
      yield pending
  if joining:
    yield pending

func tokens*(code: string): seq[Token] =
  ## The tokens of one logical line.
  const wordChars = {'A' .. 'Z', 'a' .. 'z', '0' .. '9', '_'}
  var i = 0
  while i < code.len:
    let spaced = i > 0 and code[i - 1] in {' ', '\t'}
    let c = code[i]
    if c in {' ', '\t'}:
      inc i
    elif c == '"':
      var text = ""
      inc i
      while i < code.len:
        if code[i] == '"':
          if i + 1 < code.len and code[i + 1] == '"':
            text.add '"'
            inc i
          else:
            break
        else:
          text.add code[i]
        inc i
      inc i
      result.add Token(kind: tkText, text: text, spaced: spaced)
    elif c in {'A' .. 'Z', 'a' .. 'z'}:
      var j = i
      while j < code.len and code[j] in wordChars:
        inc j
      if j < code.len and code[j] in typeSuffixes and
          (j + 1 >= code.len or code[j + 1] notin wordChars):
        inc j
      result.add Token(kind: tkWord, text: code[i ..< j], spaced: spaced)
      i = j
    elif c in {'0' .. '9', '.'} and
        (c != '.' or (i + 1 < code.len and code[i + 1] in {'0' .. '9'})):
      var j = i
      while j < code.len and code[j] in {'0' .. '9', '.', 'e', 'E'}:
        inc j
      result.add Token(kind: tkNumber, text: code[i ..< j], spaced: spaced)
      i = j
    elif c == ':' and i + 1 < code.len and code[i + 1] == '=':
      result.add Token(kind: tkSymbol, text: ":=", spaced: spaced)
      i += 2
    else:
      result.add Token(kind: tkSymbol, text: $c, spaced: spaced)
      inc i

func isWord*(t: Token, word: string): bool =
  ## `t` is the identifier or keyword `word`; VBA ignores case.
  t.kind == tkWord and cmpIgnoreCase(t.text, word) == 0

iterator statements*(code: string): seq[Token] =
  ## The statements of one logical line, split at `:`; a `Rem` ends the line.
  var s: seq[Token]
  var stopped = false
  for t in tokens(code):
    if not stopped:
      if t.kind == tkSymbol and t.text == ":":
        if s.len > 0:
          yield s
        s = @[]
      elif s.len == 0 and t.isWord("Rem"):
        stopped = true
      else:
        s.add t
  if s.len > 0:
    yield s

func moduleName*(data: string): Option[(string, int)] =
  ## The `Attribute VB_Name` value and its line, or none.
  for l in logicalLines(data):
    let t = tokens(l.code)
    if t.len == 4 and t[0].isWord("Attribute") and t[1].isWord("VB_Name") and
        t[2].text == "=" and t[3].kind == tkText:
      return some((t[3].text, l.line))
  none((string, int))

func closing(s: seq[Token], open: int): int =
  ## The index of the `)` matching the `(` at `open`, or `s.len`.
  var depth = 0
  for i in open ..< s.len:
    if s[i].text == "(" and s[i].kind == tkSymbol:
      inc depth
    elif s[i].text == ")" and s[i].kind == tkSymbol:
      dec depth
      if depth == 0:
        return i
  s.len

func groups(s: seq[Token], first, last: int): seq[(int, int)] =
  ## The comma-separated parts of `s[first ..< last]` at parenthesis depth 0, as index
  ## ranges; none for an empty range.
  if first >= last:
    return
  var depth = 0
  var start = first
  for i in first ..< last:
    if s[i].kind == tkSymbol:
      case s[i].text
      of "(":
        inc depth
      of ")":
        dec depth
      of ",":
        if depth == 0:
          result.add (start, i)
          start = i + 1
      else:
        discard
  result.add (start, last)

func formalAt(s: seq[Token], first, last: int): Formal =
  ## The parameter in `s[first ..< last]`: an optional `Optional`, `ByVal` or `ByRef`,
  ## the name, then `As Type`.
  var i = first
  if i < last and s[i].isWord("Optional"):
    inc i
  if i < last and (s[i].isWord("ByVal") or s[i].isWord("ByRef")):
    result.byVal = s[i].isWord("ByVal")
    inc i
  if i < last and s[i].kind == tkWord:
    result.name = s[i].text
    inc i
  if i < last and s[i].isWord("As") and i + 1 < last and s[i + 1].kind == tkWord:
    result.typ = s[i + 1].text

func afterParen(s: seq[Token], close: int): string =
  ## The type after the `)` at `close`, or "" when the statement has none.
  if close + 2 < s.len and s[close + 1].isWord("As") and s[close + 2].kind == tkWord:
    s[close + 2].text
  else:
    ""

func declares*(data: string): seq[Declare] =
  ## Every `Declare` statement of the module, with its parameters and return type.
  for l in logicalLines(data):
    for s in statements(l.code):
      var i = 0
      if i < s.len and (s[i].isWord("Public") or s[i].isWord("Private")):
        inc i
      if i < s.len and s[i].isWord("Declare"):
        inc i
        if i < s.len and s[i].isWord("PtrSafe"):
          inc i
        if i + 4 < s.len and (s[i].isWord("Function") or s[i].isWord("Sub")) and
            s[i + 2].isWord("Lib") and s[i + 3].kind == tkText:
          var d = Declare(line: l.line, name: s[i + 1].text, lib: s[i + 3].text)
          var j = i + 4
          if j + 1 < s.len and s[j].isWord("Alias") and s[j + 1].kind == tkText:
            d.alias = s[j + 1].text
            j += 2
          while j < s.len and s[j].text != "(":
            inc j
          if j < s.len:
            let close = closing(s, j)
            for (first, last) in groups(s, j + 1, close):
              d.params.add formalAt(s, first, last)
            d.returns = afterParen(s, close)
          result.add d

func headerMatches(data: string, host: VbaHost): bool =
  ## Whether a generated header in the first lines carries `headerLabel` for `host`.
  let mark = ".dll" & headerLabel(spec(host)) & ". Do not edit"
  for line in data.split('\n', 2):
    if line.startsWith("' Generated by nimvba ") and mark in line:
      result = true

func formatProblems*(data, file: string, host: VbaHost): seq[Problem] =
  ## Where `data` breaks the module file rules: a byte that is not ASCII (the first per
  ## line), a line of 1,024 characters or more, line ends other than CRLF (counted once,
  ## with the first line), or a generated header that is missing or is not the label
  ## `headerLabel` builds for `host`.
  if not headerMatches(data, host):
    result.add Problem(
      line: 2, message: file & ": module header does not match host " & $host
    )
  var line = 1
  var start = 0
  var lfOnly, loneCr, firstLf, firstCr = 0
  var nonAscii = false
  proc ended(result: var seq[Problem], stop: int) =
    if stop - start > maxLine:
      result.add Problem(
        line: line,
        message:
          file & " line " & $line & " has " & $(stop - start) &
          " characters; VBA imports lines of at most " & $maxLine,
      )

  for i, c in data:
    if c == '\n':
      let cr = i > start and data[i - 1] == '\r'
      if not cr:
        inc lfOnly
        if firstLf == 0:
          firstLf = line
      result.ended(
        if cr:
          i - 1
        else:
          i
      )
      inc line
      start = i + 1
      nonAscii = false
    elif c == '\r' and (i + 1 >= data.len or data[i + 1] != '\n'):
      inc loneCr
      if firstCr == 0:
        firstCr = line
    elif ord(c) >= 0x80 and not nonAscii:
      nonAscii = true
      result.add Problem(
        line: line,
        message:
          file & " line " & $line & " column " & $(i - start + 1) & ": byte 0x" &
          toHex(ord(c), 2) & " is not ASCII; a module " &
          "must be ASCII to import the same in every code page",
      )
  if start < data.len:
    result.ended(data.len)
  if lfOnly > 0:
    result.add Problem(
      line: firstLf,
      message:
        file & ": " & $lfOnly & " line(s) end with LF only, the first is line " &
        $firstLf & "; expected CRLF",
    )
  if loneCr > 0:
    result.add Problem(
      line: firstCr,
      message:
        file & ": " & $loneCr & " CR(s) without LF, the first on line " & $firstCr &
        "; expected CRLF",
    )

func sigParam(s: seq[Token], first, last: int): SigParam =
  ## The parameter's name, and whether a call may omit it.
  var i = first
  if i < last and s[i].isWord("Optional"):
    result.optional = true
    inc i
  if i < last and s[i].isWord("ParamArray"):
    result.optional = true
    inc i
  if i < last and (s[i].isWord("ByVal") or s[i].isWord("ByRef")):
    inc i
  if i < last and s[i].kind == tkWord:
    result.name = s[i].text

func namedArg(s: seq[Token], first, last: int): string =
  ## The name before `:=` at parenthesis depth 0, or "" when the argument is positional.
  var depth = 0
  for i in first ..< last:
    if s[i].kind != tkSymbol:
      continue
    if s[i].text == "(":
      inc depth
    elif s[i].text == ")":
      dec depth
    elif depth == 0 and s[i].text == ":=" and i > first and s[i - 1].kind == tkWord:
      return s[i - 1].text

func argumentNames(s: seq[Token], first, last: int): seq[string] =
  ## One entry per argument in `s[first ..< last]`; "" when that argument is positional.
  for (a, b) in groups(s, first, last):
    result.add namedArg(s, a, b)

func signatureResult*(text: string): string =
  ## The type after the parameter list of a procedure header, or "" when it has none.
  let s = tokens(text)
  var open = 0
  while open < s.len and s[open].text != "(":
    inc open
  if open >= s.len:
    return ""
  afterParen(s, closing(s, open))

func publicProcs*(data: string): seq[Signature] =
  ## The module's `Public` (or unmarked) `Function`, `Sub` and `Declare` statements.
  for l in logicalLines(data):
    for s in statements(l.code):
      var i = 0
      if i < s.len and (s[i].isWord("Public") or s[i].isWord("Static")):
        inc i
      if i < s.len and s[i].isWord("Declare"):
        inc i
        if i < s.len and s[i].isWord("PtrSafe"):
          inc i
      if i + 1 < s.len and (s[i].isWord("Function") or s[i].isWord("Sub")) and
          s[i + 1].kind == tkWord:
        var open = i + 2
        while open < s.len and s[open].text != "(":
          inc open
        var sig = Signature(
          line: l.line, name: s[i + 1].text, text: l.code.splitWhitespace.join(" ")
        )
        for (first, last) in groups(s, open + 1, closing(s, open)):
          if s[first].isWord("ParamArray"):
            sig.maxArgs = -1
          elif sig.maxArgs >= 0:
            inc sig.maxArgs
            if not s[first].isWord("Optional") and sig.minArgs == sig.maxArgs - 1:
              inc sig.minArgs
          let p = sigParam(s, first, last)
          if p.name.len > 0:
            sig.params.add p
        result.add sig

func procBody*(data: string, line: int): seq[seq[Token]] =
  ## The statements of the procedure whose header is on logical line `line`, up to its
  ## `End Function` or `End Sub`.
  for l in logicalLines(data):
    if l.line > line:
      for s in statements(l.code):
        if s.len > 1 and s[0].isWord("End") and
            (s[1].isWord("Function") or s[1].isWord("Sub")):
          return
        result.add s

func isDeclaration(s: seq[Token]): bool =
  ## A statement that declares rather than calls: `Dim`, `Const`, a procedure header, a
  ## module-level variable, a `Type` field (`name As Type`).
  const heads = [
    "Dim", "ReDim", "Const", "Declare", "Sub", "Function", "Property", "Type", "Enum",
    "Event", "Implements", "Public", "Private", "Friend", "Static", "Global", "Option",
    "Attribute",
  ]
  for h in heads:
    if s[0].isWord(h):
      return true
  s.len >= 2 and s[1].isWord("As")

func isHeader(s: seq[Token]): bool =
  ## A `Sub`, `Function` or `Property` header (not a `Declare`).
  var i = 0
  while i < s.len and (
    s[i].isWord("Public") or s[i].isWord("Private") or s[i].isWord("Friend") or
    s[i].isWord("Static")
  )
  :
    inc i
  i < s.len and
    (s[i].isWord("Sub") or s[i].isWord("Function") or s[i].isWord("Property"))

func declaredNames(s: seq[Token]): seq[string] =
  ## The names a declaration introduces: a procedure's parameters, or the variables and
  ## constants of `Dim`, `ReDim`, `Static`, `Const` and module-level `Private`/`Public`.
  const skipped = [
    "Public", "Private", "Friend", "Global", "Static", "Dim", "ReDim", "Const",
    "Preserve", "WithEvents", "Optional", "ByVal", "ByRef", "ParamArray",
  ]
  var i = 0
  while i < s.len and skipped.anyIt(s[i].isWord(it)):
    inc i
  if i < s.len and
      (s[i].isWord("Sub") or s[i].isWord("Function") or s[i].isWord("Property")):
    var open = i
    while open < s.len and s[open].text != "(":
      inc open
    for (first, last) in groups(s, open + 1, closing(s, open)):
      var k = first
      while k < last and skipped.anyIt(s[k].isWord(it)):
        inc k
      if k < last:
        result.add s[k].text.toLowerAscii
  elif i > 0 and i < s.len and
      not (
        s[i].isWord("Type") or s[i].isWord("Enum") or s[i].isWord("Declare") or
        s[i].isWord("Event")
      ):
    for (first, last) in groups(s, i, s.len):
      var k = first
      while k < last and skipped.anyIt(s[k].isWord(it)):
        inc k
      if k < last and s[k].kind == tkWord:
        result.add s[k].text.toLowerAscii

func bare(name: string): string =
  ## `name` in lower case, without the type suffix its word token carries (`local$`).
  result = name.toLowerAscii
  if result.len > 0 and result[^1] in typeSuffixes:
    result.setLen result.len - 1

func namesFromDeclare(data: string): seq[string] =
  ## Names a `Declare` introduces for the keyword check, looser than `declares`. A
  ## type-suffix token between the name and `Lib` is skipped, and the statement may end at
  ## the Lib string, with or without `Alias`.
  for l in logicalLines(data):
    for s in statements(l.code):
      var i = 0
      if i < s.len and (s[i].isWord("Public") or s[i].isWord("Private")):
        inc i
      if i < s.len and s[i].isWord("Declare"):
        inc i
        if i < s.len and s[i].isWord("PtrSafe"):
          inc i
        if i + 1 < s.len and (s[i].isWord("Function") or s[i].isWord("Sub")):
          var j = i + 2
          if j < s.len and s[j].kind == tkSymbol and s[j].text.len == 1 and
              s[j].text[0] in typeSuffixTokens:
            inc j
          if j + 1 < s.len and s[j].isWord("Lib") and s[j + 1].kind == tkText:
            result.add bare(s[i + 1].text)
            j += 2
            if j + 1 < s.len and s[j].isWord("Alias") and s[j + 1].kind == tkText:
              j += 2
            while j < s.len and s[j].text != "(":
              inc j
            if j < s.len:
              let close = closing(s, j)
              for (first, last) in groups(s, j + 1, close):
                result.add bare(formalAt(s, first, last).name)

func declaredNames*(data: string): seq[string] =
  ## The names the module `data` declares in three forms, in lower case and without a type
  ## suffix (`Dim local$` gives `local`): a variable or constant, a parameter, and a
  ## procedure or `Declare`. A type-suffix token between a `Declare` name and `Lib`
  ## (`&`, `^`, or `$%&!#@^` as its own token) is skipped, and a `Declare` that ends at
  ## the Lib string, with or without `Alias`, is collected. Every other declaring form
  ## (a line label, a `Type` or `Enum` name or member, the module's own name, an `Event`,
  ## a `#Const`) is not collected: it is left to Excel's compile.
  result.add namesFromDeclare(data)
  for l in logicalLines(data):
    for s in statements(l.code):
      if isDeclaration(s):
        for name in declaredNames(s):
          result.add bare(name)
        if isHeader(s):
          var i = 0
          while not (
            s[i].isWord("Sub") or s[i].isWord("Function") or s[i].isWord("Property")
          )
          :
            inc i
          if s[i].isWord("Property"):
            inc i # Get, Let or Set
          if i + 1 < s.len:
            result.add bare(s[i + 1].text)

func endsOperand(s: seq[Token], i: int): bool =
  ## Whether an expression can end with `s[i]`, so that a `Step` after it is the keyword
  ## and not a value.
  const operators = [
    "To", "Mod", "And", "Or", "Xor", "Not", "Eqv", "Imp", "Like", "Is", "AddressOf",
    "TypeOf", "New",
  ]
  let t = s[i]
  case t.kind
  of tkNumber, tkText:
    true
  of tkWord:
    not operators.anyIt(t.isWord(it))
  of tkSymbol:
    case t.text
    of ")", "]":
      true
    of "%", "&", "^", "#", "@", "$":
      # a type suffix or the end of a date
      not t.spaced
    of "!":
      # `rs!name` is a member
      i > 0 and s[i - 1].kind == tkNumber
    else:
      false

func forStep(s: seq[Token]): int =
  ## The index of the `Step` keyword of a `For ... To ...` header in `s`, or -1.
  var inFor, afterTo = false
  for i, t in s:
    if t.isWord("For"):
      inFor = true
    elif inFor and t.isWord("To"):
      afterTo = true
    elif afterTo and t.isWord("Step") and endsOperand(s, i - 1):
      return i
  -1

func isSyntax(s: seq[Token], i: int): bool =
  ## `s[i]` is `Error` of `On Error` (or `On Local Error`), or the `Step` of a `For` header.
  if s[i].isWord("Error"):
    i > 0 and (
      s[i - 1].isWord("On") or
      (i > 1 and s[i - 1].isWord("Local") and s[i - 2].isWord("On"))
    )
  else:
    i == forStep(s)

func calls*(data, module: string, watched: openArray[string]): seq[Call] =
  ## The calls in `data` to a name in `watched`, to a name that starts with `<module>_`, or
  ## written `<module>.<name>`, with the arguments each passes (`""` in `argNames` is
  ## positional, a name is `name:=`). Case does not matter, as in VBA. A statement starts a
  ## line or follows `:`, `Then` or `Else`. A `Dim` or `ReDim` is still a declaration, but a
  ## call in its bounds (`Dim x(addInts(1, 2))`) is checked.
  ##
  ## A watched name used as VBA's own syntax is not a call: `On Error`, the `Step` of a
  ## `For ... To` header, and anything in a `Declare` (`PtrSafe`, `Lib`, `Alias`). A
  ## statement `Error` with one positional argument is VBA's `Error` statement, also when
  ## `error` is watched, so its argument count is never judged.
  let prefix = module.toLowerAscii & "_"
  var moduleNames, localNames: seq[string] # declared here: they shadow the watched names
  var inProc = false # VBA puts module-level declarations before the first procedure
  for l in logicalLines(data):
    for s in statements(l.code):
      let bounds = s.len > 0 and (s[0].isWord("Dim") or s[0].isWord("ReDim"))
      if isDeclaration(s):
        let names = declaredNames(s)
        if isHeader(s):
          localNames = names
          inProc = true
        elif inProc:
          localNames.add names
        else:
          moduleNames.add names
      if isDeclaration(s) and not bounds:
        continue
      var depth = 0
      for i, t in s:
        if t.kind == tkSymbol and t.text == "(":
          inc depth
        if not bounds or depth > 0:
          var head = i # where the call's name starts, its module included
          var qualified = false
          var take = t.kind == tkWord
          if take and i > 0 and s[i - 1].text == ".":
            # `<module>.<name>`; a member of anything else is not this module's
            qualified = i >= 2 and s[i - 2].isWord(module)
            take = qualified
            head = i - 2
          if take and not qualified:
            let name = t.text.toLowerAscii
            take = name.startsWith(prefix)
            for w in watched:
              take = take or cmpIgnoreCase(w, t.text) == 0
            take = take and name notin localNames and name notin moduleNames
          if take and not isSyntax(s, i):
            # without parentheses its arguments run to the end of the statement
            let bare =
              head == 0 or s[head - 1].isWord("Then") or s[head - 1].isWord("Else") or
              (head == 1 and s[0].kind == tkNumber)
            var c = Call(line: l.line, name: t.text, qualified: qualified)
            if i + 1 < s.len and s[i + 1].text == "(" and not (bare and s[i + 1].spaced):
              c.argNames = argumentNames(s, i + 2, closing(s, i + 1))
            elif bare:
              var stop = i + 1
              while stop < s.len and not s[stop].isWord("Else"):
                inc stop
              c.argNames = argumentNames(s, i + 1, stop)
            c.args = c.argNames.len
            if not (
              bare and not qualified and t.isWord("Error") and c.argNames == @[""]
            ):
              result.add c
        if t.kind == tkSymbol and t.text == ")":
          dec depth

func sameCode(s, want: seq[Token]): bool =
  ## Whether two statements are the same tokens, case aside.
  s.len == want.len and
    zip(s, want).allIt(
      it[0].kind == it[1].kind and cmpIgnoreCase(it[0].text, it[1].text) == 0
    )

func raisesRefusal(s: seq[Token], name: string): bool =
  ## An `Err.Raise` with the text of the refusal of a call from a cell of export `name`.
  let text = name & " cannot be used in a cell: it is not marked vbaFormula"
  s.len > 3 and sameCode(s[0 .. 2], tokens("Err.Raise")) and
    s.anyIt(it.kind == tkText and it.text == text)

iterator refusalProblems*(
    data: string, line: int, name: string, host: VbaHost, vbaOnlyFunction: bool
): string =
  ## Checks the first statements of a wrapper against the host's worksheet rules.
  let body = procBody(data, line)
  if host == vhExcel and vbaOnlyFunction:
    let test = tokens("If TypeName(Application.Caller) = \"Range\" Then")
    if body.len < 2 or not sameCode(body[0], test) or not raisesRefusal(body[1], name):
      yield
        " is \"cell\": false, but its function does not first refuse a call from a " &
        "worksheet cell"
  elif body.anyIt(raisesRefusal(it, name)):
    if host != vhExcel:
      yield " refuses a call from a worksheet cell in " & spec(host).program
    else:
      yield
        " refuses a call from a worksheet cell, but is not a function with \"cell\": false"
