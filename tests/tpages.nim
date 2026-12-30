## The structure of the Markdown pages, read as GitHub shows them (`tests/tdoclinks.nim` checks
## the HTML of `nim docs` instead). In README.md and every `.md` file under docs/: a relative link
## leads to a file or folder that exists, and its `#anchor` to a heading of that page; every page
## under docs/ is reached from docs/index.md; README.md links to docs/index.md and has at most
## 150 lines. The release that README.md names is the version of nimvba.nimble, and the
## README describes CI's Linux and Windows builds. The READMEs under
## contrib/devcontainer/ and examples/ have their links into README.md and docs/ checked the same
## way. A link label must open in the same block where it closes. No page may leave a fenced block
## open. An http(s) link is not followed. `docs/api.md` must be what `nim apidoc` writes from
## the sources (`tools/apidoc.nim`), and the Markdown pages must not link to the heading
## `#other-office-programs`, which the hosts guide replaced.
## Saw fail first, each with its check removed from `faults`:
## - dead file: a link to a file that is not there passed.
## - dead anchor: a link to a heading that is not there passed.
## - orphan page: a page under docs/ that no link reaches passed.
## - unclosed fence: a block that hid the rest of its page passed.
## - README without the link: a README.md that does not lead to docs/index.md passed.
## - broken label: with `](` accepted without `[`, missing labels passed both reachability checks.
## - front page: with README.md padded to 151 lines, the `frontPage` block failed.
## - host guide: leaving the index link on the README heading failed the direct link check.
## Saw fail first: with README.md's release line naming 2.0.0, `releaseLine` failed with
## "README.md does not name release 2.1.0".
## With the old "Every push" claim, `releaseLine` failed with
## "README.md does not describe CI's Linux and Windows builds".
## Saw fail first with a stale page, a renamed heading, the index link missing and the
## checks for a failed compiler and an undocumented export removed one at a time.

import std/[algorithm, assertions, os, parseutils, sequtils, sets, strutils, tables]
from std/unicode import Rune, `$`, `==`, isAlpha, runes, toLower
import ../tools/apidoc

type Page = object
  links: seq[tuple[line: int, target: string]]
  brokenLabels: seq[int]
  anchors: HashSet[string]
  unclosed: int ## the line of a fence that nothing closes, else 0

func withoutCode(text: string): string =
  ## `text` with its code spans blanked, line ends kept.
  result = text
  var i = 0
  while i < text.len:
    if text[i] == '\\':
      i += 2
    elif text[i] == '`':
      let ticks = text.skipWhile({'`'}, i)
      var at = text.find('`', i + ticks)
      while at >= 0 and text.skipWhile({'`'}, at) != ticks:
        at = text.find('`', at + text.skipWhile({'`'}, at))
      if at >= 0:
        for k in i ..< at + ticks:
          if text[k] != '\n':
            result[k] = ' '
        i = at
      i += ticks
    else:
      inc i

iterator linkBounds(text: string): tuple[at, stop: int] =
  ## Yields the positions of `]` and `)` in each inline link. A stop of -1 marks a missing `[`.
  var at, depth = 0
  while at < text.len:
    case text[at]
    of '\\':
      inc at
    of '[':
      inc depth
    of ']':
      let hasLabel = depth > 0
      if hasLabel:
        dec depth
      if text.continuesWith("](", at):
        if hasLabel:
          let stop = text.find(')', at + 2)
          if stop >= 0:
            yield (at, stop)
            at = stop
        else:
          yield (at, -1)
    else:
      discard
    inc at

proc addLinks(page: var Page, block0: string, first: int) =
  ## Adds the links and broken labels of a paragraph starting on line `first`.
  let text = block0.withoutCode
  for (at, stop) in text.linkBounds:
    let line = first + text.substr(0, at).count('\n')
    if stop < 0:
      page.brokenLabels.add line
    else:
      let words = text.substr(at + 2, stop - 1).splitWhitespace
      if words.len > 0:
        page.links.add (line, words[0].strip(chars = {'<', '>'}))
  var line = first
  for row in text.splitLines:
    # A reference definition: "[name]: target".
    let bare = row.strip(trailing = false)
    let colon = bare.find("]:")
    if bare.startsWith("[") and not bare.startsWith("[^") and colon > 0:
      let words = bare.substr(colon + 2).splitWhitespace
      if words.len > 0:
        page.links.add (line, words[0].strip(chars = {'<', '>'}))
    inc line

proc addAnchor(page: var Page, seen: var CountTable[string], title: string) =
  ## Adds the anchor GitHub gives a heading: small letters, "-" for a space, other marks and
  ## the targets of links left out; a repeated one ends in "-1", "-2".
  var words = ""
  var start = 0
  for (at, stop) in title.withoutCode.linkBounds:
    if stop >= 0:
      words.add title.substr(start, at)
      start = stop + 1
  words.add title.substr(start)
  var name = ""
  for letter in words.strip.runes:
    if letter == Rune(' '):
      name.add '-'
    elif letter.isAlpha or (letter.int < 128 and char(letter) in Digits + {'-', '_'}):
      name.add $letter.toLower
  var anchor = name
  while anchor in page.anchors:
    seen.inc name
    anchor = name & "-" & $seen[name]
  page.anchors.incl anchor

proc readPage(path: string): Page =
  result = Page()
  var
    seen: CountTable[string]
    fence = "" # the marks that opened the block we are in
    para = "" # the lines of the paragraph, list item or table so far
    first = 0 # the number of its first line
    number = 0

  template flush() =
    result.addLinks(para, first)
    para = ""

  for line in readFile(path).splitLines:
    inc number
    let bare = line.strip
    var mark = ""
    if bare.startsWith("```") or bare.startsWith("~~~"):
      mark = bare.substr(0, bare.skipWhile({bare[0]}) - 1)
    let info = bare.substr(mark.len)
    let hashes = bare.skipWhile({'#'})
    if fence.len > 0:
      if mark.startsWith(fence) and info.len == 0:
        fence = ""
        result.unclosed = 0
    elif mark.len > 0 and (mark[0] == '~' or '`' notin info):
      flush()
      fence = mark
      result.unclosed = number
    elif bare.len == 0:
      flush()
    elif hashes in 1 .. 6 and (bare.len == hashes or bare[hashes] == ' '):
      flush()
      var title = bare.substr(hashes).strip
      let closing = title.strip(leading = false, chars = {'#'})
      if closing.len == 0 or closing.endsWith(' '):
        title = closing
      result.addAnchor(seen, title)
      result.addLinks(line, number)
    elif para.len > 0 and para[0] notin {'-', '*', '+', '>', '|'} and
        (bare.allCharsInSet({'='}) or bare.allCharsInSet({'-'})):
      result.addAnchor(seen, para.replace('\n', ' '))
      flush()
    else:
      if bare.startsWith("- ") or bare.startsWith("* ") or bare.startsWith("+ "):
        flush()
      if para.len == 0:
        first = number
        para = bare
      else:
        para.add "\n" & bare
  flush()

func leadsTo(source, link: string): string =
  ## The file or folder a relative link of `source` names.
  let path = link.split('#', 1)[0]
  if path.len == 0:
    source
  else:
    normalizedPath(source.parentDir / path)

func external(link: string): bool =
  link.startsWith("http://") or link.startsWith("https://") or link.startsWith(
    "mailto:"
  )

proc faults(root: string): seq[string] =
  ## What is wrong with the pages of the checkout at `root`, one line for each.
  let
    root = root.normalizedPath # the separators of the paths that links lead to
    readme = root / "README.md"
    docs = root / "docs"
    index = docs / "index.md"
  var whole = @[readme] # every link of these is checked
  for path in walkDirRec(docs):
    if path.endsWith(".md"):
      whole.add path
  var others: seq[string] # only their links into `whole`
  # Windows takes a wildcard in the last part of a path only.
  for folder in walkDirs(root / "examples" / "*"):
    if fileExists(folder / "README.md"):
      others.add folder / "README.md"
  if fileExists(root / "contrib" / "devcontainer" / "README.md"):
    others.add root / "contrib" / "devcontainer" / "README.md"
  whole.sort
  others.sort

  var pages: Table[string, Page]
  proc page(path: string): Page =
    if path notin pages:
      pages[path] = readPage(path)
    pages[path]

  result = @[]
  for source in whole & others:
    let name = source.relativePath(root, '/')
    if source.page.unclosed > 0:
      result.add name & ":" & $source.page.unclosed & ": the fence is not closed"
    for line in source.page.brokenLabels:
      result.add name & ":" & $line & ": ](: link label has no opening '['"
    for (line, link) in source.page.links:
      if not link.external:
        let target = leadsTo(source, link)
        if source in whole or target == readme or target.isRelativeTo(docs):
          let at = name & ":" & $line & ": " & link & ": "
          let parts = link.split('#', 1)
          if not (fileExists(target) or dirExists(target)):
            result.add at & "no such file"
          elif parts.len == 2 and target.endsWith(".md"):
            if parts[1] notin target.page.anchors:
              result.add at & "no such heading"

  var reached = [index].toHashSet
  var next = @[index]
  while next.len > 0:
    let source = next.pop
    if fileExists(source):
      for (_, link) in source.page.links:
        if not link.external:
          let target = leadsTo(source, link)
          if target.endsWith(".md") and not reached.containsOrIncl(target):
            next.add target
  for path in whole:
    if path.isRelativeTo(docs) and path notin reached:
      result.add path.relativePath(root, '/') & ": not reached from docs/index.md"

  var linked = false
  if fileExists(readme):
    for (_, link) in readme.page.links:
      linked = linked or (not link.external and leadsTo(readme, link) == index)
  if not linked:
    result.add "README.md: no link to docs/index.md"

proc faultsOf(files: openArray[(string, string)]): seq[string] =
  ## The faults of a checkout that holds `files`, each a path and its text.
  let root = getTempDir() / "nimvba-tpages-" & $getCurrentProcessId()
  createDir(root)
  defer:
    removeDir(root)
  for (path, text) in files:
    createDir((root / path).parentDir)
    writeFile(root / path, text)
  faults(root)

const
  Readme = ("README.md", "# Top\n\n[pages](docs/index.md)\n")
  Index = ("docs/index.md", "# Index\n")

block brokenLabels:
  let found = faultsOf {
    Readme[0]: "# Top\n\npages](docs/index.md)\n",
    Index[0]:
      Index[1] & "[link](#index \"[\") extra](#index) [after](recovered.md)\n" &
      "[left open\n\nArchitecture](architecture.md)\n## Note](text)\n[heading](#notetext)\n",
    "docs/architecture.md": "# Architecture\n",
    "docs/recovered.md": "# Recovered\n",
    "contrib/devcontainer/README.md": "[plain] README](../../README.md)\n",
    "examples/one/README.md": "\\[escaped](../../docs/index.md)\n`[` stray](\n",
  }
  doAssert found ==
    @[
      "README.md:3: ](: link label has no opening '['",
      "docs/index.md:2: ](: link label has no opening '['",
      "docs/index.md:5: ](: link label has no opening '['",
      "docs/index.md:6: ](: link label has no opening '['",
      "contrib/devcontainer/README.md:1: ](: link label has no opening '['",
      "examples/one/README.md:1: ](: link label has no opening '['",
      "examples/one/README.md:2: ](: link label has no opening '['",
      "docs/architecture.md: not reached from docs/index.md",
      "README.md: no link to docs/index.md",
    ], found.join("\n")

block soundPages:
  let found = faultsOf {
    "README.md":
      "# Top\r\n\r\n[pages](docs/index.md#index) [web](https://example.invalid/x.md)\r\n" &
      "`[code](none.md)` and `a\r\n[b](none.md)` [folder](docs/)\r\n\r\n" &
      "````md\r\n```\r\n[fenced](none.md)\r\n````\r\n~~~\r\n# not a heading\r\n~~~ x\r\n[x](none.md)\r\n~~~\r\n" &
      "```inline``` code\r\n\r\n[^1]: note.\r\n",
    "docs/index.md":
      "# Index\n## ⚠ Gotchas\n## 1 · Jörg's `var_x`: a [link](other.md) ##\n## Twice\n" &
      "## Twice\n## Twice\nUnder\nlined\n---\n\n[1](#-gotchas)\n" &
      "[2](#1--jörgs-var_x-a-link) [3](#twice) [4](#twice-1) [5](#twice-2)\n" &
      "[6](#under-lined) [top](../README.md#top \"title\")\n\n[ref]: <other.md#other>\n\n" &
      "## Literal `a](text)`\n[heading](#literal-atext)\n" &
      "[label [with brackets] and\n" &
      "an escaped \\](none.md) close](nested.md) [![preview](preview.md)](gallery.md)\n" &
      "[unfinished](\n",
    "docs/other.md": "Other\n=====\n",
    "docs/nested.md": "# Nested\n",
    "docs/preview.md": "# Preview\n",
    "docs/gallery.md": "# Gallery\n",
  }
  doAssert found.len == 0, found.join("\n")

block deadFile:
  let found = faultsOf {
    Readme[0]:
      Readme[1] &
      "\n- a `\n- [b](gone.md) `\n\n[r]: lost/\n## [h](h.md)\n\\`[e](e.md)`\n",
    Index[0]: Index[1],
  }
  doAssert found ==
    @[
      "README.md:6: gone.md: no such file", "README.md:8: lost/: no such file",
      "README.md:9: h.md: no such file", "README.md:10: e.md: no such file",
    ], found.join("\n")

block deadAnchor:
  let found = faultsOf {
    Readme[0]: Readme[1],
    Index[0]:
      "# Index\n## A\n[1](#a-1)\n[2](../README.md#none)\n```\n# B\n```\n[3](#b)\n\n- item\n---\n[4](#--item)\n",
  }
  doAssert found ==
    @[
      "docs/index.md:3: #a-1: no such heading",
      "docs/index.md:4: ../README.md#none: no such heading",
      "docs/index.md:8: #b: no such heading",
      "docs/index.md:12: #--item: no such heading",
    ], found.join("\n")

block orphanPage:
  let found = faultsOf {
    Readme[0]: Readme[1],
    Index[0]: Index[1] & "`[no](more/lost.md)`\n",
    "docs/more/lost.md": "[back](../index.md)\n",
  }
  doAssert found == @["docs/more/lost.md: not reached from docs/index.md"],
    found.join("\n")

block unclosedFence:
  let found = faultsOf {
    Readme[0]: Readme[1],
    Index[0]: Index[1],
    "examples/one/README.md": "text\n\n````\n[x](../../docs/gone.md)\n```\n",
  }
  doAssert found == @["examples/one/README.md:3: the fence is not closed"],
    found.join("\n")

block readmeWithoutLink:
  let found = faultsOf {"README.md": "# Top\n`docs/index.md`\n", Index[0]: Index[1]}
  doAssert found == @["README.md: no link to docs/index.md"], found.join("\n")

block otherPages:
  const Links =
    "[a](none.nim) [b](#none)\n[c](../../README.md#none)\n[d](../../docs/gone.md)\n"
  let found = faultsOf {
    Readme[0]: Readme[1],
    Index[0]: Index[1],
    "examples/one/README.md": Links,
    "contrib/devcontainer/README.md": Links,
  }
  var expected: seq[string]
  for name in ["contrib/devcontainer/README.md", "examples/one/README.md"]:
    expected.add name & ":2: ../../README.md#none: no such heading"
    expected.add name & ":3: ../../docs/gone.md: no such file"
  doAssert found.sorted == expected.sorted, found.join("\n")

block releaseLine:
  let root = currentSourcePath().parentDir.parentDir
  let readme = readFile(root / "README.md")
  var version = ""
  for line in lines(root / "nimvba.nimble"):
    if line.startsWith("version"):
      version = line.split('"')[1]
  doAssert "Current release: " & version & " ([releases](" in readme,
    "README.md does not name release " & version
  doAssert "CI builds and tests it on Linux and Windows." in readme,
    "README.md does not describe CI's Linux and Windows builds"

block apiErrors:
  let root = getTempDir() / "nimvba-api-" & $getCurrentProcessId()
  createDir(root / "src/nimvba")
  defer:
    removeDir(root)
  doAssertRaises OSError:
    discard apiPage(root)
  writeFile(root / "src/nimvba.nim", "proc lonely*() = discard\n")
  writeFile(root / "src/nimvba/cell.nim", "")
  writeFile(root / "src/nimvba/exports.nim", "")
  try:
    discard apiPage(root)
    doAssert false, "accepted an undocumented export"
  except ValueError as e:
    doAssert "lonely" in e.msg, e.msg

block apiReference:
  let root = currentSourcePath().parentDir.parentDir
  let path = root / "docs/api.md"
  let page = apiPage(root)
  doAssert fileExists(path) and readFile(path) == page,
    "docs/api.md is stale. Run nim apidoc"
  var titles: seq[string] = @[]
  for line in page.splitLines:
    if line.startsWith("### "):
      titles.add line.substr(4)
  const expected = [
    "errNull", "errDiv0", "errValue", "errRef", "errName", "errNum", "errNA",
    "CellKind", "Cell", "emptyCell", "numberCell", "booleanCell", "stringCell",
    "errorCell", "Equality (`==`)", "tryNumber", "toNumber", "vbaExport", "vbaFormula",
    "vbaMap",
  ]
  doAssert titles == @expected, "unexpected API headings: " & $titles

block theCheckout:
  let found = faults(currentSourcePath().parentDir.parentDir)
  doAssert found.len == 0, "\n" & found.join("\n")

block frontPage:
  const limit = 150
  let
    text = readFile(currentSourcePath().parentDir.parentDir / "README.md")
    lines = text.countLines - ord(text.endsWith('\n'))
  doAssert lines <= limit,
    "README.md has " & $lines & " lines, at most " & $limit &
      ": move text to a page under docs/"

block hostsGuide:
  let
    root = currentSourcePath().parentDir.parentDir
    index = root / "docs" / "index.md"
  doAssert readPage(index).links.anyIt(it.target == "guide/hosts.md"),
    "docs/index.md: link directly to guide/hosts.md"
  # Saw fail first: with README.md's link to the old anchor put back, this block failed.
  for path in [root / "README.md", index]:
    doAssert not readPage(path).links.anyIt(it.target == "#other-office-programs"),
      path.relativePath(root, '/') &
        ": links to #other-office-programs, not guide/hosts.md"

block checkGuide:
  # The README has no such section: every page links to the guide itself.
  # Saw fail first: with the old link left in docs/guide/worksheet.md, this block failed.
  let root = currentSourcePath().parentDir.parentDir
  for path in walkDirRec(root / "docs"):
    if path.endsWith(".md"):
      doAssert not readPage(path).links.anyIt(
        it.target.endsWith("#checking-a-dll-without-excel")
      ), path.relativePath(root, '/') & ": link to guide/check-dll.md, not the README"
