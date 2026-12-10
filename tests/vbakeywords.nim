## The names a VBA module declares that the library's own list reserves.

import std/sequtils
import nimvba/vbanames
from ../tools/nimvbacheck/vbamodule import declaredNames

func keywordNames*(bas: string): seq[string] =
  ## The reserved names `bas` declares, in lower case, on this library's list of VBA keywords.
  declaredNames(bas).filterIt(isVbaKeyword(it))
