## Guard test for tools/deps.nim check: the nimble file's `requires` and atlas.lock must agree,
## on throwaway projects: direct and transitive requirements locked, every entry required, URLs
## matched with their owner (forge aliases too), commit pins kept, features followed only when
## selected, comments and blank lines inside lists handled, the recorded nimble file present;
## and `deps add`'s report on a package's own requirements.
## Comparing only the Atlas section lets `check` pass when the lock omits `--path:"src"`.
## Reading past the end marker makes `check` reject the section-only lock for the wrong reason.
## Treating a markerless lock copy as a section duplicates project settings on regen.
## Skipping config recovery loses project settings on regen and add. Skipping the mark rule
## for either copy lets `check` pass it, or `regen` and `add` write a damaged section into
## both files (atlasMarks). Accepting any two marks passes an end above its begin; accepting
## any begin and end among more passes a second section; suggesting regen beside a fault names
## a command that refuses. Rebuilding the section from its paths alone drops a feature's define.
## Removing `showCfgDiff`'s trailing loop for nim.cfg hides an extra last line of nim.cfg;
## removing the one for the lock hides its last line once nim.cfg is gone (cfgTails).
## Validating the config during a dry add refuses the preview.
## Omitting either side of the comparison hides changed lines. Listing all locked lines
## in the diagnostic falsely reports `--noNimblePath` as missing.
## With the name-only checker, a mismatched commit pin and a requirement after a comment
## line both pass the check.
## Removing the visited-feature check makes a two-package cycle time out. Using an absolute
## add argument truncates the reported name when the fixture path contains spaces. Matching
## only the package name marks the other owner's requirement as locked. Restoring commit
## signing makes fixture setup fail under a signing policy with no available signer.
## The path regressions fail if a bare tilde ends a target, `~=` stays attached to a target,
## or backslashes stop delimiting names.
## `run` fails on any LeakSanitizer report, because a leak's exit code can equal an expected
## refusal's. No leak of `targetOf` was seen under AddressSanitizer with Nim 2.4.4.

import std/[json, monotimes, os, osproc, strutils, times]

type Dep = tuple[key, url, nimble: string]
  ## nimble: the package's own nimble text ("" = none)

const
  cfgBegin = "############# begin Atlas config section ##########"
  cfgEnd = "############# end Atlas config section   ##########"
  emptySection = @[cfgBegin, "--noNimblePath", cfgEnd, ""]

proc main*() =
  ## Runs dependency checks against temporary projects and a local Git package.
  let fx = getTempDir() / "nimvba tdeps-" & $getCurrentProcessId()
  removeDir(fx)
  createDir(fx)
  let tool = fx / "deps".addFileExt(ExeExt)
  let src = currentSourcePath().parentDir.parentDir / "tools" / "deps.nim"
  # The nested build has a private cache and accepts optional NIM_TEST_FLAGS.
  let (cout, ccode) = execCmdEx(
    quoteShell(getCurrentCompilerExe()) & " c --hints:off --warnings:off " &
      getEnv("NIM_TEST_FLAGS") & " --nimcache:" & quoteShell(fx / "cache") & " -o:" &
      quoteShell(tool) & " " & quoteShell(src)
  )
  doAssert ccode == 0, cout
  var n = 0

  proc run(args: string, workingDir = ""): (string, int) =
    result = execCmdEx(quoteShell(tool) & " " & args, workingDir = workingDir)
    # LeakSanitizer can exit with the same code as an expected command failure.
    doAssert "LeakSanitizer: detected memory leaks" notin result[0], result[0]

  # The config, paths and Nimble copy agree with the lock, isolating requirement validation.
  proc project(
      nimble: string,
      deps: seq[Dep],
      keepNimble = true,
      nimbleName = "proj.nimble",
      commit = "0".repeat(40),
  ): string =
    inc n
    let root = fx / ("p" & $n)
    var cfg = @[cfgBegin, "--noNimblePath"]
    let items = newJObject()
    for d in deps:
      createDir(root / "deps" / d.key)
      if d.nimble.len > 0:
        writeFile(root / "deps" / d.key / d.key & ".nimble", d.nimble)
      items[d.key] =
        %*{"dir": "$deps/" & d.key, "url": d.url, "commit": commit, "version": ""}
      cfg.add "--path:\"deps/" & d.key & "\""
    cfg.add [cfgEnd, ""]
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
    result = root

  proc check(
      nimble: string,
      deps: seq[Dep],
      keepNimble = true,
      nimbleName = "proj.nimble",
      commit = "0".repeat(40),
  ): (string, int) =
    let root = project(nimble, deps, keepNimble, nimbleName, commit)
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
      let root = fx / ("p" & $n)
      let cfg = root / "nim.cfg"
      let section = readFile(cfg)
      let whole = "# ours\n--path:\"src\"\n\n" & section & "\n--define:after\n"
      writeFile(cfg, whole)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and "outside the Atlas section" in o and "--path:\"src\"" in o and
        "--noNimblePath" notin o and "fix: deps regen" in o,
        "lines the lock does not have:\n" & o
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and readFile(cfg) == whole,
        "regen changed the project's own lines:\n" & o
      var locked: seq[string]
      for line in parseFile(root / "atlas.lock")["nimcfg"]:
        locked.add line.getStr
      doAssert locked.join("\n") == whole, "the lock's copy: " & $locked
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 0, "check after regen:\n" & o

    block markerlessCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let lock = parseFile(path)
      lock["nimcfg"] = %newSeq[string]()
      writeFile(path, lock.pretty)
      removeFile(cfg)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 0, "check with no config and an empty lock copy:\n" & o
      for copy in [@["# ours", "--path:\"src\"", ""], newSeq[string]()]:
        lock["nimcfg"] = %copy
        writeFile(path, lock.pretty)
        writeFile(cfg, copy.join("\n"))
        (o, c) = run("regen --root:" & quoteShell(root))
        let once = readFile(cfg)
        let pinned = readFile(path)
        doAssert c == 0 and once.count("--path:\"src\"") == min(copy.len, 1),
          "regen duplicated a markerless lock's project path:\n" & once
        doAssert cfgEnd in once, "regen did not write an empty Atlas section:\n" & once
        (o, c) = run("regen --root:" & quoteShell(root))
        doAssert c == 0 and readFile(cfg) == once and readFile(path) == pinned,
          "second regen changed a markerless fixture:\n" & readFile(cfg)
        (o, c) = run("check --root:" & quoteShell(root))
        doAssert c == 0, "check after regen of a markerless lock:\n" & o

    block restoreCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let whole = "--path:\"src\"\n" & readFile(cfg) & "\n--define:after\n"
      writeFile(cfg, whole)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0, o
      let pinned = readFile(path)
      removeFile(cfg)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 0 and readFile(cfg) == whole, "regen did not restore nim.cfg:\n" & o
      doAssert readFile(path) == pinned, "regen changed the lock during recovery"

    block damagedCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let pinned = readFile(path)
      let cut = readFile(cfg).replace(cfgEnd & "\n", "") & "--define:after\n"
      writeFile(cfg, cut)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and "nim.cfg has Atlas marks at line 1." in o,
        "regen accepted a damaged nim.cfg:\n" & o
      doAssert readFile(cfg) == cut and readFile(path) == pinned,
        "a refused regen wrote something"

    block unclosedLockCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let lock = parseFile(path)
      lock["nimcfg"] = %readFile(cfg).replace(cfgEnd & "\n", "").splitLines
      writeFile(path, lock.pretty)
      let pinned = readFile(path)
      let before = readFile(cfg)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and "atlas.lock's nimcfg has Atlas marks at" in o,
        "regen accepted a lock with an unclosed Atlas section:\n" & o
      doAssert readFile(cfg) == before and readFile(path) == pinned,
        "a refused regen wrote something"
      (o, c) = run("add RUNNER~1/foo --root:" & quoteShell(root), workingDir = fx)
      doAssert c == 1 and "atlas.lock" in o and not dirExists(root / "deps"),
        "add accepted a lock with an unclosed Atlas section:\n" & o
      removeFile(cfg)
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and "atlas.lock's nimcfg has Atlas marks at" in o and
        not fileExists(cfg), "regen with no nim.cfg did not name atlas.lock:\n" & o
      doAssert readFile(path) == pinned, "a refused regen changed the lock"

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
      doAssert c == 1 and "atlas.lock nimcfg:" & $section.len & ": " & cfgEnd in o,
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

    # add: a package a/foo that requires b/foo is not "in the lock" because of its own name.
    let repo = fx / "RUNNER~1" / "foo"
    createDir(repo)
    writeFile(repo / "foo.nimble", "requires \"https://github.com/b/foo\"\n")
    let git = "git -c user.name=t -c user.email=t@t -c init.defaultBranch=main"
    for cmd in [" init -q", " add -- foo.nimble", " commit -q --no-gpg-sign -m x"]:
      let (gout, gcode) = execCmdEx(git & cmd, workingDir = repo)
      doAssert gcode == 0, gout
    let root = project("", @[])
    (o, c) = run("add RUNNER~1/foo --dry --root:" & quoteShell(root), workingDir = fx)
    doAssert c == 0 and o.startsWith("add   foo @ "),
      "add did not report package foo:\n" & o
    doAssert "requires https://github.com/b/foo  NOT IN THE LOCK" in o,
      "add counted b/foo as the package itself:\n" & o
    doAssert " -> deps/foo," in o, "add did not place foo in deps/:\n" & o

    block addWholeCfg:
      for gone in [false, true]:
        let root = project("", @[])
        let cfg = root / "nim.cfg"
        let before = "# ours\n--path:\"src\"\n\n"
        let after = "\n--define:after\n"
        let define = "--define:\"feature.foo.x\""
        let section = readFile(cfg).replace(cfgEnd, define & "\n" & cfgEnd)
        let lock = parseFile(root / "atlas.lock")
        lock["nimcfg"] = %section.splitLines
        writeFile(root / "atlas.lock", lock.pretty)
        writeFile(cfg, before & section & after)
        if gone:
          (o, c) = run("regen --root:" & quoteShell(root))
          doAssert c == 0, o
          removeFile(cfg)
        (o, c) = run("add RUNNER~1/foo --root:" & quoteShell(root), workingDir = fx)
        doAssert c == 0, "add failed:\n" & o
        let whole = readFile(cfg)
        doAssert whole.startsWith(before) and whole.endsWith(after) and
          "--path:\"deps/foo\"" in whole,
          "add lost project settings or omitted its path, nim.cfg gone = " & $gone &
            ":\n" & whole
        doAssert whole.count(define) == 1, "add lost the section's define:\n" & whole
        doAssert parseFile(root / "atlas.lock")["nimcfg"] == %whole.splitLines,
          "add did not save the whole config"

    block addDamagedCfg:
      let root = project("", @[])
      let cfg = root / "nim.cfg"
      let path = root / "atlas.lock"
      let pinned = readFile(path)
      let cut = readFile(cfg).replace(cfgEnd & "\n", "") & "--define:after\n"
      writeFile(cfg, cut)
      (o, c) = run("add RUNNER~1/foo --root:" & quoteShell(root), workingDir = fx)
      doAssert c == 1 and "nim.cfg has Atlas marks at line 1." in o,
        "add accepted a damaged nim.cfg:\n" & o
      doAssert readFile(cfg) == cut and readFile(path) == pinned and
        not dirExists(root / "deps"), "a refused add wrote something"
      (o, c) = run("add RUNNER~1/foo --dry --root:" & quoteShell(root), workingDir = fx)
      doAssert c == 0 and "dry run, nothing written" in o, "add dry run failed:\n" & o

    block atlasMarks:
      const
        own = "--path:\"src\""
        fileMarks = "nim.cfg has Atlas marks at "
        lockMarks = "atlas.lock's nimcfg has Atlas marks at "
        rule =
          "Expected no Atlas marks or exactly one begin mark followed by one end mark."
      for (cfg, locked, fault) in [
        (@[cfgBegin, own], emptySection, fileMarks & "line 1"),
        (@[cfgEnd, own, cfgBegin], emptySection, fileMarks & "line 1, line 3"),
        (
          @[cfgEnd, own] & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5",
        ),
        (
          @[cfgBegin, own] & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5",
        ),
        (emptySection & @[cfgBegin], emptySection, fileMarks & "line 1, line 3, line 5"),
        (@[own, cfgEnd], emptySection, fileMarks & "line 2"),
        (
          emptySection & emptySection,
          emptySection,
          fileMarks & "line 1, line 3, line 5, line 7",
        ),
        (emptySection, @[own, cfgBegin], lockMarks & "line 2"),
        (emptySection, @[cfgBegin] & emptySection, lockMarks & "line 1, line 2, line 4"),
      ]:
        let root = project("", @[])
        let lock = parseFile(root / "atlas.lock")
        lock["nimcfg"] = %locked
        let lockText = lock.pretty
        let cfgText = cfg.join("\n")
        writeFile(root / "atlas.lock", lockText)
        writeFile(root / "nim.cfg", cfgText)
        for cmd in ["check", "regen", "add RUNNER~1/foo"]:
          (o, c) = run(cmd & " --root:" & quoteShell(root), workingDir = fx)
          doAssert c == 1 and (fault & ". " & rule) in o,
            cmd & " missed " & fault & ":\n" & o
          doAssert "fix: deps regen" notin o, "check suggested a refused regen:\n" & o
          doAssert readFile(root / "nim.cfg") == cfgText and
            readFile(root / "atlas.lock") == lockText, cmd & " changed a file"
          doAssert not dirExists(root / "deps"), "a refused add cloned"

      let root = project("", @[])
      let lock = parseFile(root / "atlas.lock")
      lock["nimcfg"] = %[own, cfgBegin]
      writeFile(root / "atlas.lock", lock.pretty)
      writeFile(root / "nim.cfg", cfgEnd)
      (o, c) = run("check --root:" & quoteShell(root))
      doAssert c == 1 and (fileMarks & "line 1") in o and (lockMarks & "line 2") in o,
        "check missed one of two faults:\n" & o
      (o, c) = run("regen --root:" & quoteShell(root))
      doAssert c == 1 and (lockMarks & "line 2") in o,
        "regen missed the lock fault:\n" & o

    let addRoot =
      project("", @[("foo", "https://github.com/a/foo", ""), ("foo~", "", "")])
    createDir(addRoot / "deps" / "occupied")
    writeFile(addRoot / "deps" / "occupied" / "keep", "")
    for target in [
      "https://github.com/a/foo", "gh:a/foo", "/home/a/foo", r"C:\Users\a\foo",
      r"C:\Users\RUNNER~1\foo", "C:\\Users\\a\\foo\\",
    ]:
      for suffix in ["", "~= 1.2", " ~= 1.2", ">= 1.0", " >= 1.0", "#head", " #head"]:
        let req = target & suffix
        (o, c) = run(
          "add " & quoteShell(req) & " --dry --dir:occupied --root:" &
            quoteShell(addRoot)
        )
        doAssert c != 0 and "foo is already in the lock" in o,
          "add did not find the locked package for " & req & ":\n" & o
    (o, c) = run(
      "add " & quoteShell(r"C:\Users\a\foo~") & " --dry --dir:occupied --root:" &
        quoteShell(addRoot)
    )
    doAssert c != 0 and "foo~ is already in the lock" in o,
      "add did not keep the trailing tilde:\n" & o
  finally:
    removeDir(fx)

main()
