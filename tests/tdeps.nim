## Guard test for tools/deps.nim check: the nimble file's `requires` and atlas.lock must agree,
## on throwaway projects: direct and transitive requirements locked, every entry required, URLs
## matched with their owner, unselected features and comments ignored, the nimble file present.

import std/[json, os, osproc, strutils]

type Dep = tuple[key, url, nimble: string] ## nimble: the package's own nimble text ("" = none)

proc main*() =
  let fx = getTempDir() / "nimvba-tdeps-" & $getCurrentProcessId()
  removeDir(fx)
  createDir(fx)
  let tool = fx / "deps".addFileExt(ExeExt)
  let src = currentSourcePath().parentDir.parentDir / "tools" / "deps.nim"
  let (cout, ccode) = execCmdEx(quoteShell(getCurrentCompilerExe()) &
    " c --hints:off --warnings:off -o:" & quoteShell(tool) & " " & quoteShell(src))
  doAssert ccode == 0, cout
  var n = 0

  # A project whose nim.cfg, paths and nimble copy agree with its lock, so only `requires`
  # can make check fail. Returns check's output and exit code.
  proc check(nimble: string; deps: seq[Dep]; keepNimble = true): (string, int) =
    inc n
    let root = fx / ("p" & $n)
    var cfg = @["############# begin Atlas config section ##########", "--noNimblePath"]
    let items = newJObject()
    for d in deps:
      createDir(root / "deps" / d.key)
      if d.nimble.len > 0: writeFile(root / "deps" / d.key / d.key & ".nimble", d.nimble)
      items[d.key] = %*{"dir": "$deps/" & d.key, "url": d.url, "commit": "0".repeat(40),
                        "version": ""}
      cfg.add "--path:\"deps/" & d.key & "\""
    cfg.add ["############# end Atlas config section   ##########", ""]
    createDir(root)
    let lock = %*{"items": items, "nimcfg": cfg,
                  "nimbleFile": {"filename": "proj.nimble", "content": nimble.split('\n')}}
    writeFile(root / "atlas.lock", lock.pretty)
    writeFile(root / "nim.cfg", cfg.join("\n"))
    if keepNimble: writeFile(root / "proj.nimble", nimble)
    execCmdEx(quoteShell(tool) & " check --root:" & quoteShell(root))

  const winim = "https://github.com/khchen/winim"
  let child: Dep = ("child", "https://github.com/a/child", "")
  try:
    var (o, c) = check("requires \"nim >= 2.0\"\nrequires \"" & winim & " >= 3.9\"\n",
      @[("winim", winim, "requires \"child\"\n"), child])
    doAssert c == 0, "a locked transitive requirement:\n" & o

    (o, c) = check("requires \"winim\"\n", @[("winim", winim, "requires \"child >= 1\"\n")])
    doAssert c == 1 and "winim" in o and "child" in o, "an unlocked transitive requirement:\n" & o

    (o, c) = check("requires \"winim\", \"missing\"\n", @[("winim", winim, "")])
    doAssert c == 1 and "missing" in o, "an unlocked direct requirement:\n" & o

    (o, c) = check("requires \"winim\"\n", @[("winim", winim, ""), child])
    doAssert c == 1 and "child" in o, "an entry nothing requires:\n" & o

    (o, c) = check("requires \"https://github.com/other-owner/winim\"\n", @[("winim", winim, "")])
    doAssert c == 1 and "other-owner" in o, "another owner's URL matched the lock:\n" & o

    (o, c) = check("requires \"git@github.com:KHCHEN/winim.git\"\n", @[("winim", winim, "")])
    doAssert c == 0, "the ssh form of the locked URL:\n" & o

    (o, c) = check("requires \"winim\"\nfeature \"extras\":\n  requires \"child\"\n\n" &
      "task t, \"\":\n  discard\n", @[("winim", winim, "feature \"x\":\n  requires \"y\"\n")])
    doAssert c == 0, "an unselected feature's requirement counted:\n" & o

    (o, c) = check("requires \"winim\" # previously \"oldpkg\"\n", @[("winim", winim, "")])
    doAssert c == 0, "a comment read as a requirement:\n" & o

    (o, c) = check("requires \"winim#head\"\n", @[("winim", winim, "")])
    doAssert c == 0, "a # inside the string:\n" & o

    (o, c) = check("requires \"winim\"\n", @[("winim", winim, "")], keepNimble = false)
    doAssert c == 1 and "proj.nimble" in o, "a missing nimble file the lock records:\n" & o
  finally:
    removeDir(fx)

main()
