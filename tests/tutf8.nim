## `replaceInvalidUtf8` and `invalidUtf8At` of tools/nimvbacheck/utf8.nim. The first makes
## the text a DLL printed strict UTF-8 (RFC 3629) before nimvbacheck reports it. The second
## is the byte offset of argument text that is not RFC 3629, refused before any call.
## Saw fail first: with a loop over std/unicode's `validateUtf8`, an encoded surrogate, a
## three- or four-byte overlong form and a code point above U+10FFFF stay unchanged, and
## `invalidUtf8At` reports -1 for them.
import std/[assertions, strutils]
import ../tools/nimvbacheck/utf8

proc replaced(s: string): string =
  result = s
  replaceInvalidUtf8(result)

block validTextIsUnchanged:
  # The first and last code point of every row of the RFC's table.
  for s in [
    "", "plain\0text\x7F", "\xC2\x80\xDF\xBF", "\xE0\xA0\x80\xE0\xBF\xBF",
    "\xE1\x80\x80\xEC\xBF\xBF", "\xED\x80\x80\xED\x9F\xBF", "\xEE\x80\x80\xEF\xBF\xBF",
    "\xF0\x90\x80\x80\xF0\xBF\xBF\xBF", "\xF1\x80\x80\x80\xF3\xBF\xBF\xBF",
    "\xF4\x80\x80\x80\xF4\x8F\xBF\xBF",
  ]:
    doAssert replaced(s) == s, escape(s) & " became " & escape(replaced(s))

const invalid = {
  # stray continuation and lead bytes
  "a\x80b\xBFc": "a?b?c",
  "a\xC2b": "a?b",
  "\xFF\xFE": "??",
  "\xF5\x80\x80\x80": "????",
  "\xC2\x80\x80": "\xC2\x80?",
  # overlong forms
  "\xC0\x80": "??",
  "\xC1\xBF": "??",
  "\xE0\x80\x80": "???",
  "\xE0\x9F\xBF": "???",
  "\xF0\x80\x80\x80": "????",
  "\xF0\x8F\xBF\xBF": "????",
  # encoded surrogates
  "\xED\xA0\x80": "???",
  "\xED\xBF\xBF": "???",
  # above U+10FFFF
  "\xF4\x90\x80\x80": "????",
  # truncated at the end, or by what follows
  "a\xC3": "a?",
  "a\xE2\x82": "a??",
  "a\xF0\x9F\x98": "a???",
  "\xE2\x82x": "??x",
  "\xE2\xC3\xA9": "?\xC3\xA9",
}

block invalidBytesBecomeQuestionMarks:
  for (s, expected) in invalid:
    doAssert replaced(s) == expected, escape(s) & " became " & escape(replaced(s))

block cutInsideASequence:
  # The tool keeps 2,000 bytes of what the DLL printed; the cut can split a character.
  let cut = (repeat('a', 1999) & "\xC3\xA9")[0 ..< 2000]
  doAssert replaced(cut) == repeat('a', 1999) & "?"

block invalidUtf8AtNamesTheFirstBadByte:
  for s in [
    "", "plain\0text\x7F", "\xC2\x80\xDF\xBF", "\xE0\xA0\x80", "\xED\x9F\xBF",
    "\xF4\x8F\xBF\xBF",
  ]:
    doAssert invalidUtf8At(s) == -1, escape(s) & " at " & $invalidUtf8At(s)
  # Three strings: overlong, encoded surrogate, above U+10FFFF.
  doAssert invalidUtf8At("\xE0\x81\x81") == 0
  doAssert invalidUtf8At("\xED\xA0\x80") == 0
  doAssert invalidUtf8At("\xF4\x90\x80\x80") == 0
  doAssert invalidUtf8At("ab\xE0\x81\x81") == 2
  doAssert invalidUtf8At("\xC2\x80\x80") == 2
  doAssert invalidUtf8At("a\xFF") == 1
