## A VBA module (`.bas`) read as text: the rules a module file must keep to import into
## the VBA editor (ASCII, CRLF line ends, every line under 1,024 characters), its
## `Attribute VB_Name`, and its `Declare` statements.
##
## This is a scanner, not a VBA parser. It joins ` _` line continuations, drops comments
## (`'` outside a string, and `Rem`) and reads string literals as one token, so text inside
## a string or a comment is never taken for code. It does not see conditional compilation
## (`#If` branches are both read), and a comment continued with ` _` onto the next line is
## read as code on that line.

import std/[options, strutils]

type
  Logical* = object
    ## One logical line: continuations joined, the comment removed.
    line*: int ## the first physical line, from 1
    code*: string

  TokenKind* = enum
    tkWord   ## an identifier or keyword, with its type suffix (`Left$`)
    tkText   ## a string literal; `text` is its content with `""` undone
    tkNumber
    tkSymbol ## one character, or `:=`

  Token* = object
    kind*: TokenKind
    text*: string
    spaced*: bool ## white space comes before it

  Declare* = object
    ## `[Public|Private] Declare [PtrSafe] Function|Sub <name> Lib "<lib>" [Alias "<alias>"]`
    line*: int
    name*, lib*, alias*: string ## `alias` is "" when the statement has none

  Problem* = object
    line*: int
    message*: string

const maxLine = 1023 ## the longest line the VBA editor imports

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
  const wordChars = {'A'..'Z', 'a'..'z', '0'..'9', '_'}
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
    elif c in {'A'..'Z', 'a'..'z'}:
      var j = i
      while j < code.len and code[j] in wordChars:
        inc j
      if j < code.len and code[j] in {'$', '%', '!', '#', '@'} and
          (j + 1 >= code.len or code[j + 1] notin wordChars):
        inc j
      result.add Token(kind: tkWord, text: code[i ..< j], spaced: spaced)
      i = j
    elif c in {'0'..'9', '.'} and (c != '.' or (i + 1 < code.len and code[i + 1] in
        {'0'..'9'})):
      var j = i
      while j < code.len and code[j] in {'0'..'9', '.', 'e', 'E'}:
        inc j
      result.add Token(kind: tkNumber, text: code[i ..< j], spaced: spaced)
      i = j
    elif c == ':' and i + 1 < code.len and code[i + 1] == '=':
      result.add Token(kind: tkSymbol, text: ":=", spaced: spaced)
      i += 2
    else:
      result.add Token(kind: tkSymbol, text: $c, spaced: spaced)
      inc i

func isWord*(t: Token; word: string): bool =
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

func declares*(data: string): seq[Declare] =
  ## Every `Declare` statement of the module.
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
          if i + 5 < s.len and s[i + 4].isWord("Alias") and s[i + 5].kind == tkText:
            d.alias = s[i + 5].text
          result.add d

func formatProblems*(data, file: string): seq[Problem] =
  ## Where `data` breaks the module file rules: a byte that is not ASCII (the first per
  ## line), a line of 1,024 characters or more, line ends other than CRLF (counted once,
  ## with the first line).
  var line = 1
  var start = 0
  var lfOnly, loneCr, firstLf, firstCr = 0
  var nonAscii = false
  proc ended(result: var seq[Problem]; stop: int) =
    if stop - start > maxLine:
      result.add Problem(line: line, message: file & " line " & $line & " has " &
        $(stop - start) & " characters; VBA imports lines of at most " & $maxLine)
  for i, c in data:
    if c == '\n':
      let cr = i > start and data[i - 1] == '\r'
      if not cr:
        inc lfOnly
        if firstLf == 0:
          firstLf = line
      result.ended(if cr: i - 1 else: i)
      inc line
      start = i + 1
      nonAscii = false
    elif c == '\r' and (i + 1 >= data.len or data[i + 1] != '\n'):
      inc loneCr
      if firstCr == 0:
        firstCr = line
    elif ord(c) >= 0x80 and not nonAscii:
      nonAscii = true
      result.add Problem(line: line, message: file & " line " & $line & " column " &
        $(i - start + 1) & ": byte 0x" & toHex(ord(c), 2) & " is not ASCII; a module " &
        "must be ASCII to import the same in every code page")
  if start < data.len:
    result.ended(data.len)
  if lfOnly > 0:
    result.add Problem(line: firstLf, message: file & ": " & $lfOnly &
      " line(s) end with LF only, the first is line " & $firstLf & "; expected CRLF")
  if loneCr > 0:
    result.add Problem(line: firstCr, message: file & ": " & $loneCr &
      " CR(s) without LF, the first on line " & $firstCr & "; expected CRLF")
