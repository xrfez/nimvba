## Guard test: every job of the CI workflow runs only while the repository is public. The
## workflow is read as text: each job under `jobs:` has the job-level `if:` line below.
## Saw fail first: on the workflow whose one job had no `if:`, "jobs without the line: test".
## With the line removed from one of two jobs, that job was named.
## The Windows job also proves the documented commands before its test run, so a failing test
## cannot hide them. Saw fail first: with `Run native tests` moved back above them, "the step
## `Build the example DLL` does not run before `Run native tests`".
## Saw fail first: swapping each adjacent pair of guide extraction, build, file check and
## native tests named the earlier step and reported that it did not run before the next.
## With the guide's Nim check step removed, "the step `Extract the guide from
## docs/guide/getting-started.md` does not run before `Check Nim with the guide's
## hello.nim`". With `block nim 2` writing config.nims, "does not take nim block 2 as
## mytool.nim". With `block nim 3` writing other.nims, "does not take nim block 3 as
## config.nims". With the hello command removed, "does not run `nim c -r hello.nim`".
## With `git version` in place of `git --version`, the Windows Git step check failed.
## The commands typed in the workflow also appear in the docs. Saw fail first: with the old
## README extraction, "the step `Extract the release builds from docs/guide/release.md`
## does not run before `Run native tests`"; then, with `-d:release` added to the checker's
## command in README.md, "README.md: no command ...", with that step's `run:` line removed,
## "the Windows job does not run ...", and without the step that removes the example DLL,
## "the example DLL is not removed before `nimble example_mylib`". The documented command
## check also failed with `nimble example_mylib` missing from docs/architecture.md.
## Swapping each adjacent pair from the first guide's file check to the release guide's file
## check failed the step order check. Restoring the old README heading in the extraction
## failed even with the new step names. Removing a `nim` or `bat` block from Getting started,
## or an `sh` or `nim` block from the release guide, failed with the page's new block count.
## The job `oldest` pins Nim 2.2.0, so it must hold the Zig step of `linux` (same version) and
## the PATH line, and nimvba.nimble must require `nim >= 2.2.0`. Saw fail first: with the Zig
## step deleted from `oldest`, or its version changed, "does not install Zig"; with its PATH line
## deleted, "lacks echo"; with `requires "nim >= 2.4.0"`, "does not require".
## The Windows job gives its test run 1200 s per file and its job 75 minutes: the runner's
## default of 300 s stopped `trefuse` on GitHub's Windows machine. Saw fail first: with the
## step back at `nim test all --no-display`, "the Windows test step does not pass
## `--timeout:1200`"; with `timeout-minutes: 30`, "the Windows job's timeout-minutes is not 75".
## The container job's step "Say why Wine does not start, if it does not" repeats the runner's
## own start (`wineserver -f -p`, a fresh prefix, `wineboot --init`, `wine cmd /c echo ok`)
## with `WINEDEBUG=-all`, stays `continue-on-error`, and the `linux` job prints machine
## facts to compare. Saw fail first: with `wineserver -f -p` removed from the container step,
## "does not run `wineserver -f -p`"; with the `linux` job's step renamed, "the `linux` job
## has no step `Show what Wine starts on`". Both steps also run `set +e`, bound every Wine
## command with `timeout` and kill a server `-k` did not end. The `linux` step also lists
## `libc6` by the pattern `'wine|libc6'`. Saw fail first: with `set +e` removed from the
## `linux` step, "the `linux` Wine step lacks `set +e`"; with `kill -9` removed from the
## container step, "the container Wine step lacks ...". A server `-k` did not end is
## killed by the process group GNU timeout leads (`kill -9 -- "-$server"`), not the wrapper
## pid. Saw fail first: with `wine --version` still bare and the kill still `kill -9 "$server"`,
## "the container Wine step lacks `timeout --kill-after=5 30 wine --version`".
## The Windows job installs Zig with the `linux` job's step, same action and version, before
## its test run: taccept and tacceptkit build a 32-bit DLL with `zig cc`. Saw fail first: on
## the workflow whose Windows job had no Zig step, "the Windows job does not install Zig as
## the `linux` job does"; with its version changed to '0.17.0', the same message.
## Before the container ran the five variants, the startup check saw no named variants.
## The triggers: the `push` and `pull_request` branch lists name exactly `main` and `devel`.
## Saw fail first: on the file with `[master, dev]` and `[master]`, "push does not name exactly
## `main` and `devel`". Removed alone, with the file still at `[master, dev]`: no assertion
## fails, so the test passes.
## The index holds no gitlink (mode 160000), so a checkout's submodule cleanup has nothing to
## fail on. Saw fail first: with the four `.references/` gitlinks still tracked, "the index
## holds gitlinks: .references/Nim, ...".
## A newer push waits for the running CI run instead of cancelling it: `cancel-in-progress`
## is false. Saw fail first: on the file with `cancel-in-progress: true`, "ci.yml:
## cancel-in-progress is not false".
## Saw fail with a fixed compiler version in each Linux and Windows cache key or restore key.
## The oldest job cross-builds the DLL with Nim 2.2.0.
## Saw fail first without the job: "ci.yml: no job `oldest`".
## With `nim winRelease` removed, the job failed the check for that command.
## Saw fail with the headless compile step missing: "lacks run: nim test all --compile-only
## --no-display". With the export form build missing: "does not cross-compile formsfixture.nim".

import std/[assertions, os, osproc, sequtils, strutils]

const wanted =
  "    if: ${{ !github.event.repository.private }}   # free on public repositories only"

type Job = object
  name: string
  guarded: bool

proc jobs(workflow: string): seq[Job] =
  ## The keys two spaces deep under `jobs:`, and whether each holds the `wanted` line.
  var inside = false
  for line in workflow.splitLines:
    if line.len > 0 and line[0] notin {' ', '#'}:
      inside = line == "jobs:"
    elif inside and line.startsWith("  ") and line.len > 2 and line[2] notin {' ', '#'}:
      result.add Job(name: line.strip.split(':')[0])
    elif result.len > 0 and inside and line == wanted:
      result[^1].guarded = true

proc triggers(workflow, event: string): seq[string] =
  ## The branch names in the `branches:` list under the `event` trigger of `on:`.
  let
    head = "\n  " & event & ":\n    branches: ["
    at = workflow.find(head)
  doAssert at >= 0, "ci.yml: no `branches:` list under `" & event & "`"
  let stop = workflow.find("]", at + head.len)
  doAssert stop >= 0, "ci.yml: the `branches:` list under `" & event & "` is not closed"
  result = workflow[at + head.len ..< stop].split(',').mapIt(it.strip)

let
  root = currentSourcePath().parentDir.parentDir
  workflow = readFile(root / ".github" / "workflows" / "ci.yml")
  found = jobs(workflow)
  unguarded = found.filterIt(not it.guarded).mapIt(it.name)

doAssert found.len > 0, "ci.yml: no job found under `jobs:`"
doAssert unguarded.len == 0,
  "ci.yml: jobs without the line `" & wanted.strip & "`: " & unguarded.join(", ")
doAssert triggers(workflow, "push") == @["main", "devel"],
  "ci.yml: push does not name exactly `main` and `devel`"
doAssert triggers(workflow, "pull_request") == @["main", "devel"],
  "ci.yml: pull_request does not name exactly `main` and `devel`"
doAssert "\n  cancel-in-progress: false\n" in workflow,
  "ci.yml: cancel-in-progress is not false"

const
  step = "\n      - name: "
  releaseExtract = "Extract the release builds from docs/guide/release.md"
  # The workflow spells out these commands. The docs must match.
  checker = "nim c -o:bin/nimvbacheck.exe tools/nimvbacheck.nim"
  nimbleTask = "nimble example_mylib"

let start = workflow.find("\n  windows:\n")
doAssert start >= 0, "ci.yml: no job `windows`"
let
  windows = workflow[start .. ^1]
  tests = windows.find(step & "Run native tests\n")
doAssert tests >= 0, "ci.yml: no step `Run native tests`"
let gitRun = windows.find(step & "Check Git version\n        run: git --version\n")
doAssert gitRun >= 0 and
  gitRun < windows.find(step & "Install nimvba from the checkout\n"),
  "ci.yml: the Windows job does not run `git --version` before installing nimvba"
for (name, following) in [
  ("Build the example DLL", "Run native tests"),
  (
    "Extract the guide from docs/guide/getting-started.md",
    "Check Nim with the guide's hello.nim",
  ),
  ("Check Nim with the guide's hello.nim", "Build the guide's example"),
  ("Build the guide's example", "Check the guide's files"),
  ("Check the guide's files", releaseExtract),
  (releaseExtract, "Build the release guide's command"),
  ("Build the release guide's command", "Build the release guide with config.nims"),
  ("Build the release guide with config.nims", "Check the release guide's files"),
  ("Check the release guide's files", "Run native tests"),
  ("Check the DLL checker's file", "Run native tests"),
  ("Check the Nimble task's files", "Run native tests"),
]:
  let
    at = windows.find(step & name & "\n")
    nextAt = windows.find(step & following & "\n")
  doAssert at >= 0 and at < nextAt,
    "ci.yml: the step `" & name & "` does not run before `" & following & "`"
doAssert """block nim 2 > "$RUNNER_TEMP/quickstart/mytool.nim"""" in windows,
  "ci.yml: the guide extract does not take nim block 2 as mytool.nim"
doAssert """block nim 3 > "$RUNNER_TEMP/quickstart/config.nims"""" in windows,
  "ci.yml: the guide extract does not take nim block 3 as config.nims"
doAssert "## Building for Release" notin windows,
  "ci.yml: the release extraction still expects README's old `Building for Release` blocks"
for line in [
  """block sh > "$release/build.sh"""", """block nim > "$shortcut/config.nims"""",
  """block sh 2 > "$shortcut/build.sh"""",
  """diff -u "$RUNNER_TEMP/quickstart/hello.txt" hello.txt""",
  "nim c -r hello.nim > hello.txt\n          diff",
]:
  doAssert line in windows, "ci.yml: the Windows job lacks `" & line & "`"
doAssert "nim c -r hello.nim > hello.txt\n          last=" in windows,
  "ci.yml: the Windows job does not keep what the first guide's hello.nim prints"
block guide_blocks:
  for (page, counts) in [
    ("docs/guide/getting-started.md", [("nim", 3), ("bat", 1)]),
    ("docs/guide/release.md", [("sh", 2), ("nim", 1)]),
  ]:
    let lines = readFile(root / page).splitLines
    for (lang, expected) in counts:
      let actual = lines.count("```" & lang)
      doAssert actual == expected,
        page & ": found " & $actual & " " & lang & " blocks, expected " & $expected
let helloRun = windows.find("nim c -r hello.nim")
doAssert helloRun >= 0 and helloRun < tests,
  "ci.yml: the Windows job does not run `nim c -r hello.nim` before `Run native tests`"
let checkPage = "docs" / "guide" / "check-dll.md"
doAssert "\n```bat\n" & checker & "\n```\n" in
  readFile(root / checkPage).replace("\r\n", "\n"),
  checkPage & ": no bat block `" & checker & "`"
doAssert "`" & nimbleTask & "`" in readFile(root / "docs" / "architecture.md"),
  "docs/architecture.md: no command `" & nimbleTask & "`"
for command in [checker, nimbleTask]:
  let at = windows.find("\n        run: " & command & "\n")
  doAssert at >= 0 and at < tests,
    "ci.yml: the Windows job does not run `" & command & "` before `Run native tests`"
doAssert "\n        run: nim test all --no-display --timeout:1200\n" in windows,
  "ci.yml: the Windows test step does not pass `--timeout:1200`"
doAssert "\n    timeout-minutes: 75\n" in windows[0 .. tests],
  "ci.yml: the Windows job's timeout-minutes is not 75"
block wine_diagnosis:
  let
    containerAt = workflow.find("\n  container:\n")
    linuxAt = workflow.find("\n  linux:\n")
    diagName = step & "Say why Wine does not start, if it does not\n"
    diag = workflow.find(diagName, containerAt)
    stepEnd = workflow.find(step, diag + 1)
    diagStep = workflow[diag ..< stepEnd]
  doAssert containerAt >= 0 and linuxAt >= 0 and diag >= 0,
    "ci.yml: no step `Say why Wine does not start, if it does not` in `container`"
  doAssert "\n        continue-on-error: true\n" in diagStep,
    "ci.yml: the Wine diagnosis step is not `continue-on-error`"
  for part in ["wineserver -f -p", "wineboot --init", "wine cmd /c echo ok"]:
    doAssert part in diagStep,
      "ci.yml: the Wine diagnosis step does not run `" & part & "`"
  let linuxStep = workflow.find(step & "Show what Wine starts on", linuxAt)
  doAssert linuxStep >= 0 and linuxStep < containerAt,
    "ci.yml: the `linux` job has no step `Show what Wine starts on`"
  let linuxWine = workflow[linuxStep ..< containerAt]
  doAssert "wineserver -f -p" in linuxWine,
    "ci.yml: the `linux` job's Wine step does not run `wineserver -f -p`"

  for (where, text) in [("container", diagStep), ("`linux`", linuxWine)]:
    for part in [
      "set +e", "timeout --kill-after=5 120 wineboot --init",
      "timeout --kill-after=5 30 wineserver -k", "kill -9 -- \"-$server\"",
    ]:
      doAssert part in text, "ci.yml: the " & where & " Wine step lacks `" & part & "`"
  for part in [
    "timeout --kill-after=5 600 wineserver -f -p",
    "timeout --kill-after=5 120 wine cmd /c echo ok",
    "timeout --kill-after=5 30 wine --version", "'wine|libc6'",
  ]:
    doAssert part in linuxWine, "ci.yml: the `linux` Wine step lacks `" & part & "`"

block zig_on_windows:
  let
    linuxAt = workflow.find("\n  linux:\n")
    linuxEnd = workflow.find("\n  container:\n", linuxAt)
    zigAt = workflow.find("\n      - uses: mlugg/setup-zig@", linuxAt)
  doAssert linuxAt >= 0 and zigAt >= 0 and zigAt < linuxEnd,
    "ci.yml: the `linux` job does not install Zig with `mlugg/setup-zig`"
  let
    zigEnd = workflow.find("\n      - ", zigAt + 1)
    zigStep = workflow[zigAt ..< zigEnd]
    onWindows = windows.find(zigStep & "\n")
  doAssert onWindows >= 0 and onWindows < tests,
    "ci.yml: the Windows job does not install Zig as the `linux` job does:" & zigStep

block oldest_nim:
  let at = workflow.find("\n  oldest:\n")
  doAssert at >= 0, "ci.yml: no job `oldest`"
  let
    linuxAt = workflow.find("\n  linux:\n")
    oldest = workflow[at ..< linuxAt]
    zigAt = workflow.find("\n      - uses: mlugg/setup-zig@", linuxAt)
  doAssert zigAt >= 0, "ci.yml: the `linux` job does not install Zig"
  let zigStep = workflow[zigAt ..< workflow.find("\n      - ", zigAt + 1)]
  for line in [
    "https://nim-lang.org/download/nim-2.2.0-linux_x64.tar.xz",
    "942e047879fd81193b2ff3c105436a0c5016800c4e97864f90039ae204f89ded  $f\" | " &
      "sha256sum --check --strict -",
    "echo \"$RUNNER_TEMP/nim/bin\" >> \"$GITHUB_PATH\"",
    "\n        run: nim depsSync\n",
    "\n        run: nim winRelease\n",
    "\n        run: nim test ttypes tcell tborrow texports tcodegen tpublic tutf8 trefuse " &
      "--no-display\n",
    "\n        run: nim test all --compile-only --no-display\n",
  ]:
    doAssert line in oldest, "ci.yml: the `oldest` job lacks " & line.strip
  doAssert (
    "\n          flags=$(nim winFlags)\n" &
    "          mapfile -t win_flags <<< \"$flags\"\n" &
    "          nim c \"${win_flags[@]}\" --app:lib --noMain -d:release " &
    "-o:bin/formsfixture.dll tests/windows/formsfixture.nim\n"
  ) in oldest, "ci.yml: the `oldest` job does not cross-compile formsfixture.nim"
  doAssert (zigStep & "\n") in oldest,
    "ci.yml: the `oldest` job does not install Zig as the `linux` job does:" & zigStep
  let nimble = readFile(root / "nimvba.nimble")
  doAssert "\nrequires \"nim >= 2.2.0\"\n" in nimble,
    "nimvba.nimble does not require `nim >= 2.2.0`"

block nim_cache:
  let
    linuxAt = workflow.find("\n  linux:\n")
    linuxEnd = workflow.find("\n  container:\n", linuxAt)
    linux = workflow[linuxAt ..< linuxEnd]
  const prefix = "nimcache-${{ runner.os }}-${{ env.NIM_VERSION }}-"
  for (name, job) in [("linux", linux), ("windows", windows)]:
    doAssert "          key: " & prefix & "${{ github.sha }}\n" in job and
      "          restore-keys: " & prefix & "\n" in job,
      "ci.yml: the " & name & " cache keys do not use NIM_VERSION"

let removed =
  windows.find("\n        run: rm bin/MyLib.dll bin/MyLib.bas bin/MyLib.json\n")
doAssert removed >= 0 and removed < windows.find("\n        run: " & nimbleTask & "\n"),
  "ci.yml: the example DLL is not removed before `" & nimbleTask & "`"

block no_gitlinks:
  # A submodule link without `.gitmodules` breaks the checkout action's cleanup on GitHub.
  if dirExists(root / ".git") or fileExists(root / ".git"):
    let (listing, code) = execCmdEx("git ls-files -s", workingDir = root)
    doAssert code == 0, "git ls-files -s failed: " & listing
    let links = listing.splitLines.filterIt(it.startsWith("160000 "))
    let paths = links.mapIt(it.split('\t')[^1])
    doAssert links.len == 0, "the index holds gitlinks: " & paths.join(", ")
  else:
    echo "no_gitlinks: skipped, not a git checkout"
