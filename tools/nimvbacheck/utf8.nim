## Strict UTF-8 (RFC 3629) for text that comes from outside the tool.

func sequenceLen(s: string, i: int): int =
  ## The length of the well-formed sequence that starts at `s[i]`, 0 when none does.
  var second = '\x80' .. '\xBF' # narrower after some lead bytes
  case s[i]
  of '\x00' .. '\x7F':
    return 1
  of '\xC2' .. '\xDF':
    result = 2
  of '\xE0':
    result = 3
    second = '\xA0' .. '\xBF' # below is an overlong form
  of '\xE1' .. '\xEC', '\xEE' .. '\xEF':
    result = 3
  of '\xED':
    result = 3
    second = '\x80' .. '\x9F' # above is a surrogate
  of '\xF0':
    result = 4
    second = '\x90' .. '\xBF' # below is an overlong form
  of '\xF1' .. '\xF3':
    result = 4
  of '\xF4':
    result = 4
    second = '\x80' .. '\x8F' # above is past U+10FFFF
  else:
    return 0
  if i + result > s.len or s[i + 1] notin second:
    return 0
  for k in i + 2 ..< i + result:
    if s[k] notin '\x80' .. '\xBF':
      return 0

func invalidUtf8At*(s: string): int =
  ## The index of the first byte that is not part of a well-formed UTF-8 sequence, or -1
  ## when every byte is (RFC 3629).
  var i = 0
  while i < s.len:
    let n = sequenceLen(s, i)
    if n == 0:
      return i
    i += n
  -1

proc replaceInvalidUtf8*(s: var string) =
  ## Replaces with `?` each byte of `s` that is not part of a well-formed UTF-8 sequence.
  var i = 0
  while i < s.len:
    let n = sequenceLen(s, i)
    if n == 0:
      s[i] = '?'
      inc i
    else:
      i += n
