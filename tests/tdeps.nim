## Guard test for tools/deps.nim check: the nimble file's `requires` and atlas.lock must agree,
## on throwaway projects: direct and transitive requirements locked, every entry required, URLs
## matched with their owner (forge aliases too), commit pins kept, features followed only when
## selected, comments and blank lines inside lists handled, the recorded nimble file present;
## and `deps add`'s report on a package's own requirements; deps.unused excusing a locked
## package's requirement, never the project's own, and failing when stale; `check` naming a
## checkout that is not at its locked commit, and `sync` leaving a symbolic link alone.
## A line of nim.cfg outside the Atlas section must be in the lock's copy too: `atlas rep` puts
## that copy in nim.cfg's place, and CI lost `--path:"src"` when the lock held the section alone.
## `regen` never writes a damaged nim.cfg into the lock: without an end mark it refuses, a missing
## file comes back from the lock's copy; a lock's copy without a section does not grow with each
## `regen`; a real `add` keeps the project's own lines and a define inside the section.
## Misplaced marks in either copy passed when only the first section was inspected.
## Checking the marks after cloning left a clone behind on refusal.
## `add --dry` moves no commit and removes no folder; `add` refuses the place of another locked
## package; another package's longer path is no path of this one.
## The path regressions fail if a bare tilde ends a target, `~=` stays attached to a target,
## or backslashes stop delimiting names.
## Under AddressSanitizer, returning a slice of the stripped target leaked the original
## string in the locked transitive requirement case.
## Without `run`'s leak assertion, a leak on a path where the tool is expected to fail
## passed, its exit code taken for the refusal.
## Without the Git discovery ceiling, sync read the scratch project's Git repository
## for a checkout with a damaged .git. Without the branch or tag check, sync and
## add --ref both moved a checkout away from its unreferenced commit.
## Treating Git's warning about a broken branch as a matching ref lets add move it.
## Removing the visited-feature check makes the two-package cycle time out.
## Omitting showCfgDiff or either of its trailing loops hides a numbered difference.

import std/[json, monotimes, os, osproc, sequtils, strutils, times]

type Dep = tuple[key, url, nimble: string]
  ## nimble: the package's own nimble text ("" = none)

proc main*() =
  ## Runs dependency checks against temporary projects and a local Git package.
  let fx = getTempDir() / "nimvba-tdeps-" & $getCurrentProcessId()
  removeDir(fx)
  createDir(fx)
  let tool = fx / "deps".addFileExt(ExeExt)
  let src = currentSourcePath().parentDir.parentDir / "tools" / "deps.nim"
  # Built as the tester builds the tests (its --flags), in a cache of its own.
  let (cout, ccode) = execCmdEx(
    quoteShell(getCurrentCompilerExe()) & " c --hints:off --warnings:off " &
      getEnv("NIM_TEST_FLAGS") & " --nimcache:" & quoteShell(fx / "cache") & " -o:" &
      quoteShell(tool) & " " & quoteShell(src)
  )
  doAssert ccode == 0, cout
  var n = 0

  const
    beginMark = "############# begin Atlas config section ##########"
    endMark = "############# end Atlas config section   ##########"
    emptySection = @[beginMark, "--noNimblePath", endMark, ""]

  proc run(args: string, workingDir = ""): (string, int) =
    result = execCmdEx(quoteShell(tool) & " " & args, workingDir = workingDir)
    # LeakSanitizer can exit with the same code as an expected command failure.
    doAssert "LeakSanitizer: detected memory leaks" notin result[0], result[0]

  # A project whose nim.cfg, paths and nimble copy agree with its lock, so only `requires`
  # can make check fail.
  proc project(
      nimble: string,
      deps: seq[Dep],
      keepNimble = true,
      nimbleName = "proj.nimble",
      commit = "0".repeat(40),
      unused = "",
  ): string =
    inc n
    let root = fx / ("my p" & $n)
    var cfg = @["############# begin Atlas config section ##########", "--noNimblePath"]
    let items = newJObject()
    for d in deps:
      createDir(root / "deps" / d.key)
      if d.nimble.len > 0:
        writeFile(root / "deps" / d.key / d.key & ".nimble", d.nimble)
      items[d.key] =
        %*{"dir": "$deps/" & d.key, "url": d.url, "commit": commit, "version": ""}
      cfg.add "--path:\"deps/" & d.key & "\""
    cfg.add ["############# end Atlas config section   ##########", ""]
    createDir(root)
    let lock = %*{
      "items": items,
      "nimcfg": cfg,
      "nimbleFile": {"filename": "proj.nimble", "content": nimble.split('\n')},
    }
    writeFile(root / "atlas.lock", lock.pretty)
    writeFile(root / "nim.cfg", cfg.join("\n"))
    if keepNimble:
      writeFile(root / nimbleName, nimble)
    if unused.len > 0:
      writeFile(root / "deps.unused", unused)
    root

  proc check(
      nimble: string,
      deps: seq[Dep],
      keepNimble = true,
      nimbleName = "proj.nimble",
      commit = "0".repeat(40),
      unused = "",
  ): (string, int) =
    let root = project(nimble, deps, keepNimble, nimbleName, commit, unused)
    run("check --root:" & quoteShell(root))

  const winim = "https://github.com/khchen/winim"
  let child: Dep = ("child", "https://github.com/a/child", "")
  try:
    var (o, c) = check(
      "requires \"nim >= 2.0\"\nrequires \"" & winim & " >= 3.9\"\n",
      @[("winim", winim, "requires \"child\"\n"), child],
    )
    doAssert c == 0, "a locked transitive requirement:\n" & o

    block wholeCfg:
      let root = fx / ("my p" & $n)
      let section = readFile(root / "nim.cfg")
      let whole = "# ours\n--path:\"src\"\n\n" & section & "\n--define:after\n"
      writeFile(root / "nim.cfg", whole)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "outside the Atlas section" in o and "--path:\"src\"" in o and
        "--noNimblePath" notin o and "fix: deps regen" in o,
        "lines the lock does not have:\n" & o
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and readFile(root / "nim.cfg") == whole,
        "regen changed the project's own lines:\n" & o
      var locked: seq[string]
      for line in parseFile(root / "atlas.lock")["nimcfg"]:
        locked.add line.getStr
      doAssert locked.join("\n") == whole, "the lock's copy: " & $locked
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 0, "check after regen:\n" & o

      # nim.cfg gone: the lock's copy comes back, the project's own lines with it.
      # So it does for one that holds nothing.
      let lockText = readFile(root / "atlas.lock")
      for text in ["gone", "", " \n\n", "\xEF\xBB\xBF"]:
        if text == "gone":
          removeFile(root / "nim.cfg")
        else:
          writeFile(root / "nim.cfg", text)
        (o, c) = run("regen --root:" & quoteShell(root))
        doAssert c == 0 and readFile(root / "nim.cfg") == whole and "comes back" in o,
          "nim.cfg was not restored from " & text.escape & ":\n" & o
        doAssert readFile(root / "atlas.lock") == lockText, "regen changed the lock"

      # The project's line stands inside the section alone: that is none of its own lines.
      writeFile(
        root / "nim.cfg",
        whole.replace("--path:\"src\"\n", "").replace(
          "--noNimblePath\n", "--noNimblePath\n--path:\"src\"\n"
        ),
      )
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and "too: --path:\"src\"" in o,
        "a line left without a word:\n" & o
      writeFile(root / "nim.cfg", whole)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0, o

      # A line taken out of nim.cfg leaves the lock too, and regen names it.
      writeFile(root / "nim.cfg", whole.replace("--path:\"src\"\n", ""))
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and o.count("it left the lock's copy too") == 1 and
        "too: --path:\"src\"" in o, "a line left the lock without a word:\n" & o
      writeFile(root / "nim.cfg", whole)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and "it left" notin o, "regen named a line that stays:\n" & o

      # No end mark: what is the project's own cannot be told; nothing is written.
      let cut =
        whole.replace("############# end Atlas config section   ##########\n", "")
      writeFile(root / "nim.cfg", cut)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and "has Atlas marks at line 4." in o,
        "regen took a damaged nim.cfg:\n" & o
      doAssert readFile(root / "nim.cfg") == cut and
        readFile(root / "atlas.lock") == lockText, "a refused regen wrote something"
      writeFile(root / "nim.cfg", whole)

    block markerlessCfg:
      # The lock's copy without a section, as Atlas pins a nim.cfg that has none.
      let root = project("", @[])
      let bare = parseFile(root / "atlas.lock")
      bare["nimcfg"] = %newSeq[string]()
      writeFile(root / "atlas.lock", bare.pretty(2))
      removeFile(root / "nim.cfg")
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 0, "check with no config and an empty lock copy:\n" & o
      for copy in [newSeq[string](), @["# ours", "--path:\"src\"", ""]]:
        bare["nimcfg"] = %copy
        writeFile(root / "atlas.lock", bare.pretty(2))
        writeFile(root / "nim.cfg", copy.join("\n"))
        (o, c) = run("regen --root:" & quoteShell(root))
        let once = readFile(root / "nim.cfg")
        let pinned = readFile(root / "atlas.lock")
        doAssert endMark in once, "regen did not write an empty Atlas section:\n" & once
        doAssert c == 0 and once.count("--path:\"src\"") == min(copy.len, 1), once
        (o, c) = run("regen --root:" & quoteShell(root))
        doAssert c == 0 and readFile(root / "nim.cfg") == once and
          readFile(root / "atlas.lock") == pinned,
          "nim.cfg grew with a second regen:\n" & readFile(root / "nim.cfg")
        (o, c) = run("check --root:" & quoteShell(root))
        doAssert c == 0, "check after regen without a section:\n" & o

    block cfgDiff:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let lock = parseFile(path)
      let section = readFile(cfg)
      lock["nimcfg"] = %("--define:locked\n" & section).splitLines
      writeFile(path, lock.pretty)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "atlas.lock nimcfg:1: --define:locked" in o and
        "--noNimblePath" notin o, "check omitted a lock-only line:\n" & o
      writeFile(cfg, "--define:local\n" & section)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "nim.cfg:1: --define:local" in o and
        "atlas.lock nimcfg:1: --define:locked" in o,
        "check omitted one side of the config difference:\n" & o
      lock["nimcfg"] = %section.splitLines
      writeFile(path, lock.pretty)
      writeFile(cfg, section.replace("--noNimblePath", "--define:inside"))
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "Atlas section differs" in o and
        "nim.cfg:2: --define:inside" in o and "atlas.lock nimcfg:2: --noNimblePath" in o,
        "check omitted the Atlas section difference:\n" & o

    block cfgTails:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      # No final newline: a blank last element would match the lock's and hide the extra line.
      let text = readFile(cfg).strip
      let section = text.splitLines
      let lock = parseFile(path)
      lock["nimcfg"] = %section
      writeFile(path, lock.pretty)
      writeFile(cfg, text)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 0, "check with matching copies:\n" & o
      writeFile(cfg, text & "\n--define:extra")
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "nim.cfg:" & $(section.len + 1) & ": --define:extra" in o,
        "check omitted nim.cfg's last line:\n" & o
      removeFile(cfg)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "atlas.lock nimcfg:" & $section.len & ": " & endMark in o,
        "check omitted the lock's last line with nim.cfg gone:\n" & o

    (o, c) =
      check("requires \"winim\"\n", @[("winim", winim, "requires \"child >= 1\"\n")])
    doAssert c == 1 and "winim" in o and "child" in o,
      "an unlocked transitive requirement:\n" & o

    (o, c) = check("requires \"winim\", \"missing\"\n", @[("winim", winim, "")])
    doAssert c == 1 and "missing" in o, "an unlocked direct requirement:\n" & o

    (o, c) = check("requires \"winim\"\n", @[("winim", winim, ""), child])
    doAssert c == 1 and "child" in o, "an entry nothing requires:\n" & o

    (o, c) = check(
      "requires \"https://github.com/other-owner/winim\"\n", @[("winim", winim, "")]
    )
    doAssert c == 1 and "other-owner" in o,
      "another owner's URL matched the lock:\n" & o

    (o, c) =
      check("requires \"git@github.com:KHCHEN/winim.git\"\n", @[("winim", winim, "")])
    doAssert c == 0, "the ssh form of the locked URL:\n" & o

    (o, c) = check(
      "requires \"winim\"\nfeature \"extras\":\n  requires \"child\"\n\n" &
        "task t, \"\":\n  discard\n",
      @[("winim", winim, "feature \"x\":\n  requires \"y\"\n")],
    )
    doAssert c == 0, "an unselected feature's requirement counted:\n" & o

    (o, c) =
      check("requires \"winim\" # previously \"oldpkg\"\n", @[("winim", winim, "")])
    doAssert c == 0, "a comment read as a requirement:\n" & o

    (o, c) = check("requires \"winim#head\"\n", @[("winim", winim, "")])
    doAssert c == 0, "a # inside the string:\n" & o

    (o, c) = check("requires \"winim\"\n", @[("winim", winim, "")], keepNimble = false)
    doAssert c == 1 and "proj.nimble" in o,
      "a missing nimble file the lock records:\n" & o

    (o, c) = check(
      "requires \"winim\"\n", @[("winim", winim, "")], nimbleName = "other.nimble"
    )
    doAssert c == 1 and "proj.nimble" in o,
      "another nimble file stood in for the recorded one:\n" & o

    let extras = "feature \"extras\":\n  requires \"child\"\n"
    (o, c) = check("requires \"winim >= 3.9 [extras]\"\n", @[("winim", winim, extras)])
    doAssert c == 1 and "child" in o,
      "a selected feature's requirement was skipped:\n" & o
    (o, c) =
      check("requires \"winim >= 3.9 [extras]\"\n", @[("winim", winim, extras), child])
    doAssert c == 0, "a selected feature's locked requirement:\n" & o

    block dependencyCycle:
      const timeoutMs = 5_000
      let root = project(
        "requires \"winim [extras]\"\n",
        @[
          ("winim", winim, extras),
          ("child", child.url, "requires \"winim [extras]\"\n"),
        ],
      )
      let process = startProcess(
        tool, args = ["check", "--root:" & root], options = {poParentStreams}
      )
      defer:
        process.close()
      let started = getMonoTime()
      let code = process.waitForExit(timeoutMs)
      # On Windows, waitForExit can return zero after terminating a timed-out process.
      doAssert (getMonoTime() - started).inMilliseconds < timeoutMs and code == 0,
        "the two-package cycle did not pass within 5 seconds (exit " & $code & ")"

    (o, c) = check(
      "requires \"winim\",\n  # a note\n\n  \"missing\"\n", @[("winim", winim, "")]
    )
    doAssert c == 1 and "missing" in o, "a comment line ended a requires list:\n" & o
    (o, c) = check(
      "requires(\n  \"winim\", # a note\n  \"missing\"\n)\n", @[("winim", winim, "")]
    )
    doAssert c == 1 and "missing" in o, "a parenthesised list:\n" & o
    (o, c) = check(
      "#[\nrequires \"obsolete\"\n]#\nrequires \"winim\"\n", @[("winim", winim, "")]
    )
    doAssert c == 0, "a requirement inside a block comment counted:\n" & o

    (o, c) = check("requires \"gh:other-owner/winim\"\n", @[("winim", winim, "")])
    doAssert c == 1 and "other-owner" in o, "a forge alias lost its owner:\n" & o
    (o, c) = check("requires \"gh:khchen/winim >= 3.9\"\n", @[("winim", winim, "")])
    doAssert c == 0, "the forge alias of the locked URL:\n" & o

    (o, c) = check(
      "requires \"winim\", \"https://github.com/other-owner/nim\"\n",
      @[("winim", winim, "")],
    )
    doAssert c == 1 and "other-owner/nim" in o,
      "a repository called nim passed as the compiler:\n" & o

    (o, c) =
      check("requires \"winim#" & "1".repeat(40) & "\"\n", @[("winim", winim, "")])
    doAssert c == 1 and "1".repeat(40) in o,
      "a commit pin other than the locked one:\n" & o
    (o, c) = check(
      "requires \"winim#" & "a".repeat(40) & "\"\n",
      @[("winim", winim, "")],
      commit = "A".repeat(40),
    )
    doAssert c == 0, "a commit pin of the locked commit:\n" & o

    # deps.unused: a locked package's requirement the project never builds.
    let gui = "requires \"child\", \"glfw\", \"https://github.com/x/vulkan\"\n"
    (o, c) = check(
      "requires \"winim\"\n",
      @[("winim", winim, gui), child],
      unused =
        "# backends\nwinim glfw   # SDL only\nwinim https://github.com/x/vulkan.git\n",
    )
    doAssert c == 0 and "2 requirement(s)" in o,
      "deps.unused excuses a locked package's requirements:\n" & o
    (o, c) = check(
      "requires \"winim\"\n", @[("winim", winim, gui), child], unused = "winim glfw\n"
    )
    doAssert c == 1 and "vulkan" in o and "deps.unused" in o,
      "only the listed requirement is excused:\n" & o
    (o, c) = check(
      "requires \"winim\", \"glfw\"\n", @[("winim", winim, "")], unused = "proj glfw\n"
    )
    doAssert c == 1 and "proj.nimble requires" in o,
      "the project's own requirement is never excused:\n" & o
    (o, c) =
      check("requires \"winim\"\n", @[("winim", winim, "")], unused = "winim glfw\n")
    doAssert c == 1 and "line 1" in o, "a stale deps.unused line:\n" & o
    (o, c) = check(
      "requires \"winim\"\n",
      @[("winim", winim, "requires \"child\"\n"), child],
      unused = "winim child\n",
    )
    doAssert c == 1 and "in the lock after all" in o,
      "a listed requirement that is locked:\n" & o
    (o, c) = check("requires \"winim\"\n", @[("winim", winim, "")], unused = "winim\n")
    doAssert c == 1 and "want" in o, "a malformed deps.unused line:\n" & o

    # add: a package a/foo that requires b/foo is not "in the lock" because of its own name.
    let repo = fx / "RUNNER~1" / "foo"
    createDir(repo)
    writeFile(repo / "foo.nimble", "requires \"https://github.com/b/foo\"\n")
    let fixtureGit =
      "git -c user.name=t -c user.email=t@t -c init.defaultBranch=main " &
      "-c commit.gpgsign=false"
    let git = fixtureGit & " -C " & quoteShell(repo)
    for cmd in [" init -q", " add -- foo.nimble", " commit -q -m x"]:
      let (gout, gcode) = execCmdEx(git & cmd)
      doAssert gcode == 0, gout
    discard check("", @[])
    let addRoot = fx / ("my p" & $n)
    (o, c) = run("add " & quoteShell(repo) & " --dry --root:" & quoteShell(addRoot))
    doAssert c == 0 and o.startsWith("add   foo @ ") and " -> deps/foo," in o,
      "add cut the path at RUNNER~1:\n" & o
    doAssert "requires https://github.com/b/foo  NOT IN THE LOCK" in o,
      "add counted b/foo as the package itself:\n" & o

    let spaced = fx / "with spaces"
    copyDir(repo, spaced / "RUNNER~1" / "foo")
    (o, c) =
      run("add RUNNER~1/foo --dry --root:" & quoteShell(addRoot), workingDir = spaced)
    doAssert c == 0 and o.startsWith("add   foo @ "),
      "a relative add URL in a path with spaces:\n" & o

    # A real add, with nim.cfg there and gone: the project's own lines stay in both files.
    for gone in [false, true]:
      discard check("", @[])
      let root = fx / ("my p" & $n)
      let own = "# ours\n--path:\"src\"\n\n"
      let after = "\n--define:after\n"
      let define = "--define:\"feature.foo.x\""
      writeFile(
        root / "nim.cfg",
        own & readFile(root / "nim.cfg").replace(endMark, define & "\n" & endMark) &
          after,
      )
      let given = parseFile(root / "atlas.lock")
      given["nimcfg"] = %readFile(root / "nim.cfg").split("\n")
      writeFile(root / "atlas.lock", given.pretty(2))
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0, o
      if gone:
        removeFile(root / "nim.cfg")
      (o, c) = run("add " & quoteShell(repo) & " --root:" & quoteShell(root))
      doAssert c == 0, "add:\n" & o
      let cfg = readFile(root / "nim.cfg")
      doAssert cfg.startsWith(own) and cfg.endsWith(after) and
        "--path:\"deps/foo\"" in cfg, "add, nim.cfg gone = " & $gone & ":\n" & cfg
      doAssert cfg.count(define) == 1, "add lost the section's define:\n" & cfg
      var locked: seq[string]
      for line in parseFile(root / "atlas.lock")["nimcfg"]:
        locked.add line.getStr
      doAssert locked.join("\n") == cfg, "the lock's copy after add: " & $locked

    block addDamagedCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let pinned = readFile(path)
      let cut = readFile(cfg).replace(endMark & "\n", "") & "--define:after\n"
      writeFile(cfg, cut)
      (o, c) = run("add RUNNER~1/foo --root:" & quoteShell(root), workingDir = spaced)
      doAssert c == 1 and "nim.cfg has Atlas marks at line 1." in o,
        "add accepted a damaged nim.cfg:\n" & o
      doAssert readFile(cfg) == cut and readFile(path) == pinned and
        not dirExists(root / "deps"), "a refused add wrote something"
      (o, c) =
        run("add RUNNER~1/foo --dry --root:" & quoteShell(root), workingDir = spaced)
      doAssert c == 0 and "dry run, nothing written" in o, "add dry run failed:\n" & o

    block atlasMarks:
      const
        own = "--path:\"src\""
        fileMarks = "nim.cfg has Atlas marks at "
        lockMarks = "atlas.lock's nimcfg has Atlas marks at "
        rule =
          "Expected no Atlas marks or exactly one begin mark followed by one end mark."
      for (cfg, locked, fault) in [
        (@[beginMark, own], emptySection, fileMarks & "line 1"),
        (@[endMark, own, beginMark], emptySection, fileMarks & "line 1, line 3"),
        (
          @[endMark, own] & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5",
        ),
        (
          @[beginMark, own] & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5",
        ),
        (
          emptySection & @[beginMark],
          emptySection,
          fileMarks & "line 1, line 3, line 5",
        ),
        (@[own, endMark], emptySection, fileMarks & "line 2"),
        (
          emptySection & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5, line 7",
        ),
        (emptySection, @[own, beginMark], lockMarks & "line 2"),
        (
          emptySection,
          @[beginMark] & emptySection,
          lockMarks & "line 1, line 2, line 4",
        ),
      ]:
        discard check("", @[])
        let root = fx / ("my p" & $n)
        let lock = parseFile(root / "atlas.lock")
        lock["nimcfg"] = %locked
        let lockText = lock.pretty
        let cfgText = cfg.join("\n")
        writeFile(root / "atlas.lock", lockText)
        writeFile(root / "nim.cfg", cfgText)
        for cmd in ["check", "regen", "add " & quoteShell(repo)]:
          (o, c) = run(cmd & " --root:" & quoteShell(root))
          doAssert c == 1 and (fault & ". " & rule) in o,
            cmd & " missed " & fault & ":\n" & o
          doAssert "fix: deps regen" notin o, "check suggested a refused regen:\n" & o
          doAssert readFile(root / "nim.cfg") == cfgText and
            readFile(root / "atlas.lock") == lockText, cmd & " changed a file"
          doAssert not dirExists(root / "deps"), "a refused add cloned"

      discard check("", @[])
      let root = fx / ("my p" & $n)
      let lock = parseFile(root / "atlas.lock")
      lock["nimcfg"] = %*[own, beginMark]
      writeFile(root / "atlas.lock", lock.pretty)
      writeFile(root / "nim.cfg", endMark)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and (fileMarks & "line 1") in o and (lockMarks & "line 2") in o,
        "check missed one of two faults:\n" & o
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and (lockMarks & "line 2") in o,
        "regen missed the lock fault:\n" & o
      removeFile(root / "nim.cfg")
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and not fileExists(root / "nim.cfg"),
        "restored a damaged copy:\n" & o

    block dryAndPlaces:
      let (first, _) = execCmdEx(git & " rev-parse HEAD")
      let (ahead, aheadCode) = execCmdEx(git & " commit -q --allow-empty -m ahead")
      doAssert aheadCode == 0, ahead
      let (last, _) = execCmdEx(git & " rev-parse HEAD")
      discard check("", @[])
      let root = fx / ("my p" & $n)
      let place = root / "deps" / "foo"
      let add = "add " & quoteShell(repo) & " --root:" & quoteShell(root)
      # A dry run leaves an empty deps/foo, and one with a clone at its commit.
      createDir(place)
      (o, c) = run(add & " --dry")
      doAssert c == 0 and dirExists(place), "a dry run removed an empty folder:\n" & o
      let (made, madeCode) =
        execCmdEx("git clone -q " & quoteShell(repo) & " " & quoteShell(place))
      doAssert madeCode == 0, made
      (o, c) = run(add & " --dry --ref:" & first.strip)
      doAssert c == 0 and first[0 ..< 10] in o, "a dry run with --ref:\n" & o
      proc head(): string =
        execCmdEx("git -C " & quoteShell(place) & " rev-parse HEAD").output

      doAssert head() == last, "a dry run moved deps/foo"
      doAssert toSeq(walkDir(root / "deps")).len == 1, "a dry run left its clone"
      let unlocked = (readFile(root / "atlas.lock"), readFile(root / "nim.cfg"))
      (o, c) = run(add & " --ref:" & first.strip)
      doAssert c == 0 and head() == first, "add did not take the clone to --ref:\n" & o
      writeFile(root / "atlas.lock", unlocked[0])
      writeFile(root / "nim.cfg", unlocked[1])
      # A commit that no branch holds is not left behind by a move.
      let at = "git -c user.name=t -c user.email=t@t -C " & quoteShell(place)
      for cmd in [
        " checkout -q --detach", " commit -q --allow-empty --no-gpg-sign -m mine"
      ]:
        let (said, code) = execCmdEx(at & cmd)
        doAssert code == 0, said
      let mine = head()
      # Other refs do not count as a branch or tag that preserves this commit.
      let (saved, savedCode) = execCmdEx(at & " update-ref refs/other/mine HEAD")
      doAssert savedCode == 0, saved
      (o, c) = run(add & " --ref:" & first.strip)
      doAssert c == 1 and "no branch holds" in o and head() == mine,
        "add left it:\n" & o
      writeFile(place / ".git" / "refs" / "heads" / "broken", "broken\n")
      (o, c) = run(add & " --ref:" & first.strip)
      doAssert c == 1 and "no branch holds" in o and head() == mine,
        "add treated a Git warning as a branch:\n" & o
      let held = parseFile(root / "atlas.lock")
      held["items"]["foo"] =
        %*{"dir": "$deps/foo", "url": repo, "commit": first.strip, "version": ""}
      writeFile(root / "atlas.lock", held.pretty(2))
      (o, c) = run("sync --root:" & quoteShell(root))
      doAssert c == 1 and "no branch holds" in o and head() == mine,
        "sync left it:\n" & o
      let (tagged, tagCode) = execCmdEx(at & " tag --no-sign mine")
      doAssert tagCode == 0, tagged
      (o, c) = run("sync --root:" & quoteShell(root))
      doAssert c == 0 and head() == first, "sync with the commit held:\n" & o
      writeFile(root / "atlas.lock", unlocked[0])

      # A failed checkout also leaves a missing config alone.
      removeFile(root / "nim.cfg")
      # A ref that is not there: nothing is left, and the clone stays where it is.
      for dry in ["", " --dry"]:
        (o, c) = run(add & " --ref:nosuchref" & dry)
        doAssert c == 1, "add took a ref that is not there:\n" & o
        doAssert not fileExists(root / "nim.cfg"), "a failed add wrote nim.cfg"
        doAssert toSeq(walkDir(root / "deps")).len <= 1, "a failed add left its clone"
      for dir in ["foo/src", "../foo", ".foo"]:
        for dry in ["", " --dry"]:
          (o, c) = run(add & " --dir:" & dir & dry)
          doAssert c == 1 and "one folder" in o, "add took --dir:" & dir & ":\n" & o
          doAssert toSeq(walkDir(root / "deps")).len <= 1, "a refused add left a folder"
      when not defined(windows): # a link needs a right that a user there does not have
        let link = root / "deps" / "linked"
        let owned = head()
        for (target, args) in [(place, " --ref:" & last.strip), (fx / "nowhere", "")]:
          createSymlink(target, link)
          for dry in ["", " --dry"]:
            (o, c) = run(add & " --dir:linked" & args & dry)
            doAssert c == 1 and "is a symbolic link" in o, "add through a link:\n" & o
          doAssert symlinkExists(link) and head() == owned, "a link's repository moved"
          removeFile(link)
      # The place of a locked package whose checkout is not there.
      for dir in ["foo", "other"]:
        discard check("", @[("bar", "https://github.com/a/bar", "")])
        let root = fx / ("my p" & $n)
        let lockFile = root / "atlas.lock"
        writeFile(lockFile, readFile(lockFile).replace("deps/bar", "deps/foo"))
        removeDir(root / "deps")
        let before = readFile(lockFile)
        (o, c) = run(
          "add " & quoteShell(repo) & " --dry --dir:" & dir & " --root:" &
            quoteShell(root)
        )
        doAssert (c == 1 and "is the place of bar" in o) == (dir == "foo"), o
        doAssert readFile(lockFile) == before
      # deps/foobar's line is not deps/foo's.
      discard check("", @[("foo", "https://github.com/a/foo", "")])
      let near = fx / ("my p" & $n)
      createDir(near / "deps" / "foobar")
      for file in ["atlas.lock", "nim.cfg"]:
        let text = readFile(near / file)
        writeFile(
          near / file,
          text.replace("path:\"deps/foo", "path:\"deps/foobar").replace(
            "path:\\\"deps/foo", "path:\\\"deps/foobar"
          ),
        )
      (o, c) = run("check --root:" & quoteShell(near))
      doAssert c == 1 and "entry foo (deps/foo) has no --path line" in o,
        "deps/foobar stood in for deps/foo:\n" & o

    # A checkout beside the lock: check names it and passes; sync moves it, but never a link's.
    let (head, headCode) = execCmdEx(git & " rev-parse HEAD")
    doAssert headCode == 0, head
    let (second, secondCode) = execCmdEx(git & " commit -q --allow-empty -m y")
    doAssert secondCode == 0, second
    for linked in [false, true]:
      when defined(windows):
        if linked:
          continue # a link needs a right that a user there does not have
      discard check(
        "requires \"foo\"\n",
        @[("foo", repo.replace('\\', '/'), "")],
        commit = head.strip,
      )
      let
        atRoot = fx / ("my p" & $n)
        dep = atRoot / "deps" / "foo"
      removeDir(dep)
      if linked:
        createSymlink(repo, dep)
      else:
        let (cloned, cloneCode) =
          execCmdEx("git clone -q " & quoteShell(repo) & " " & quoteShell(dep))
        doAssert cloneCode == 0, cloned
      # a/foo requires b/foo, which this lock does not have: only the note is looked at here.
      (o, c) = run("check --root:" & quoteShell(atRoot))
      doAssert "note: deps/foo is at " in o and head[0 ..< 10] in o,
        "check did not name a checkout beside its lock:\n" & o
      (o, c) = run("sync --root:" & quoteShell(atRoot))
      doAssert c == 0, o
      let (now, nowCode) = execCmdEx("git -C " & quoteShell(dep) & " rev-parse HEAD")
      doAssert nowCode == 0 and (now == head) != linked,
        "sync, with a link = " & $linked & ":\n" & o
      (o, c) = run("check --root:" & quoteShell(atRoot))
      doAssert ("note: " in o) == linked, "check after sync:\n" & o
      if linked:
        doAssert "move it yourself" in o, "check sent a link's owner to sync:\n" & o
        # The link leads nowhere: named as that, by check and by sync.
        removeFile(dep)
        createSymlink(fx / "nowhere", dep)
        (o, c) = run("check --root:" & quoteShell(atRoot))
        doAssert c == 1 and "remove the link deps/foo" in o, "a dangling link:\n" & o
        (o, c) = run("sync --root:" & quoteShell(atRoot))
        doAssert c == 1 and "leads nowhere" in o, "sync passed a dangling link:\n" & o
        removeFile(dep)
        # deps/ itself a link to another tree's: refused, and that tree stays as it is.
        let other = fx / "othertree"
        createDir(other)
        discard execCmdEx(
          "git clone -q " & quoteShell(repo) & " " & quoteShell(other / "foo")
        )
        removeDir(atRoot / "deps")
        createSymlink(other, atRoot / "deps")
        (o, c) = run("sync --root:" & quoteShell(atRoot))
        doAssert c == 1 and "deps/ is a symbolic link" in o, "sync through deps/:\n" & o
        let (kept, keptCode) =
          execCmdEx("git -C " & quoteShell(other / "foo") & " branch --show-current")
        doAssert keptCode == 0 and kept.strip == "main",
          "another tree's checkout was moved: " & kept
      else:
        # git's own words when it cannot say the commit.
        writeFile(dep / ".git" / "HEAD", "nonsense\n")
        (o, c) = run("check --root:" & quoteShell(atRoot))
        doAssert "git cannot say its commit: fatal" in o, "git's message is lost:\n" & o
        # In a project that is a repository too, git may not take that one for deps/foo.
        removeDir(dep / ".git")
        createDir(dep / ".git")
        for cmd in [" init -q", " commit -q --allow-empty -m project"]:
          let (made, madeCode) = execCmdEx(fixtureGit & cmd, workingDir = atRoot)
          doAssert madeCode == 0, made
        let projectHead = execCmdEx("git rev-parse HEAD", workingDir = atRoot)
        doAssert projectHead.exitCode == 0, projectHead.output
        (o, c) = run("sync --root:" & quoteShell(atRoot))
        doAssert c == 1 and "not a git repository" in o, "sync took the project:\n" & o
        (o, c) = run("status --root:" & quoteShell(atRoot))
        doAssert c == 1 and "not a git repository" in o,
          "status took the project:\n" & o
        doAssert execCmdEx("git rev-parse HEAD", workingDir = atRoot) == projectHead,
          "dependency discovery changed the project's HEAD"

    discard check("", @[("foo", "https://github.com/a/foo", ""), ("foo~", "", "")])
    let root = fx / ("my p" & $n)
    createDir(root / "deps" / "occupied")
    writeFile(root / "deps" / "occupied" / "keep", "")
    for target in [
      "https://github.com/a/foo", "gh:a/foo", "/home/a/foo", r"C:\Users\a\foo",
      r"C:\Users\RUNNER~1\foo", "C:\\Users\\a\\foo\\",
    ]:
      for suffix in ["", "~= 1.2", " ~= 1.2", ">= 1.0", " >= 1.0", "#head", " #head"]:
        let req = target & suffix
        (o, c) = run(
          "add " & quoteShell(req) & " --dry --dir:occupied --root:" & quoteShell(root)
        )
        doAssert c != 0 and "foo is already in the lock" in o,
          "add did not find the locked package for " & req & ":\n" & o
    (o, c) = run(
      "add " & quoteShell(r"C:\Users\a\foo~") & " --dry --dir:occupied --root:" &
        quoteShell(root)
    )
    doAssert c != 0 and "foo~ is already in the lock" in o,
      "add did not keep the trailing tilde:\n" & o
  finally:
    removeDir(fx)

main()
