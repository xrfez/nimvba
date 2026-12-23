## Checks that every relative link in the HTML pages under a folder resolves: the linked
## file exists and, when the link has a fragment, that page has an `id` or `<a name>` of it. `nim docs`
## runs it on what it wrote. It prints each dead link and exits with status 1 if there is one.

import std/[os, sequtils, sets, strutils, uri]

proc quoted(html, opening: string): seq[string] =
  ## The text from each `opening`, which ends in a quote, to the next quote, with `&amp;`
  ## undone.
  var first = html.find(opening)
  while first >= 0:
    let start = first + opening.len
    let last = html.find('"', start)
    if last < 0:
      break
    result.add html[start ..< last].replace("&amp;", "&")
    first = html.find(opening, last)

proc deadLinks(folder: string): seq[string] =
  ## One line `page: link` for each relative link under `folder` that does not resolve.
  for page in walkDirRec(folder):
    if page.endsWith(".html"):
      let html = readFile(page)
      for link in quoted(html, " href=\"") & quoted(html, " src=\""):
        let target = parseUri(link)
        # A link with a scheme or a host leaves the folder: it is not checked.
        if target.scheme.len == 0 and target.hostname.len == 0:
          let file =
            if target.path.len == 0:
              page
            else:
              page.parentDir / decodeUrl(target.path, decodePlus = false)
          var found = fileExists(file)
          if found and target.anchor.len > 0:
            let linked = readFile(file)
            # `nim buildIndex` anchors its own links with `<a name=...>`, not with an `id`.
            let ids =
              (quoted(linked, " id=\"") & quoted(linked, "<a name=\"")).toHashSet
            found =
              target.anchor in ids or decodeUrl(target.anchor, decodePlus = false) in ids
          if not found:
            result.add page.relativePath(folder) & ": " & link

if paramCount() != 1:
  quit "usage: doclinks <folder>", 2
let folder = paramStr(1)
if toSeq(walkDirRec(folder)).allIt(not it.endsWith(".html")):
  quit "doclinks: no HTML page under " & folder, 2
let dead = deadLinks(folder).deduplicate
if dead.len > 0:
  quit "doclinks: dead relative links:\n" & dead.join("\n"), 1
