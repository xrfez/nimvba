## Guard test: every job of the CI workflow runs only while the repository is public. The
## workflow is read as text: each job under `jobs:` has the job-level `if:` line below.
## Saw fail first: on the workflow whose one job had no `if:`, "jobs without the line: test".
## With the line removed from one of two jobs, that job was named.
## The Windows job also proves the README's commands before its test run, so a failing test
## cannot hide them. Saw fail first: with `Run native tests` moved back above them, "the step
## `Build the example DLL` does not run before `Run native tests`".

import std/[assertions, os, sequtils, strutils]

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

let
  root = currentSourcePath().parentDir.parentDir
  workflow = readFile(root / ".github" / "workflows" / "ci.yml")
  found = jobs(workflow)
  unguarded = found.filterIt(not it.guarded).mapIt(it.name)

doAssert found.len > 0, "ci.yml: no job found under `jobs:`"
doAssert unguarded.len == 0,
  "ci.yml: jobs without the line `" & wanted.strip & "`: " & unguarded.join(", ")

const step = "\n      - name: "
let tests = workflow.find(step & "Run native tests\n")
doAssert tests >= 0, "ci.yml: no step `Run native tests`"
for name in ["Build the example DLL", "Check the Quick Start's files"]:
  let at = workflow.find(step & name & "\n")
  doAssert at >= 0 and at < tests,
    "ci.yml: the step `" & name & "` does not run before `Run native tests`"
