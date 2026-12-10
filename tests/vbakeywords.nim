## The names a VBA module declares that the library's own list reserves.

import std/sequtils
import nimvba/vbanames
from ../tools/nimvbacheck/vbamodule import declaredNames

func keywordNames*(bas: string): seq[string] =
  ## The names on this library's list of VBA keywords that `bas` declares as a variable or
  ## constant, as a parameter, or as a procedure or `Declare`, in lower case. A type-suffix
  ## token between a `Declare` name and `Lib` is skipped, and a `Declare` that ends at the
  ## Lib string, with or without `Alias`, is read. Every other declaring form (line labels,
  ## `Type` and `Enum` names and members, the module name, events, conditional constants) is
  ## left to Excel's compile.
  declaredNames(bas).filterIt(isVbaKeyword(it))
