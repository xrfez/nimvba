## Guard test for `contrib/devcontainer/`, read as text, without Docker: the folder holds its
## three files; the Dockerfile downloads the Nim and Zig versions that the Linux job of
## `.github/workflows/ci.yml` uses; `devcontainer.json` is JSON and names the Dockerfile; and
## the folder's README gives a `docker build` command for the folder.
## Saw fail first: without the folder, "contrib/devcontainer holds @[]". Then, one at a time:
## a fourth file in the folder; the Dockerfile's `NIM_VERSION`, its `ZIG_VERSION` and each of
## the two versions in ci.yml changed alone; a version written into a download address;
## `"dockerfile"` naming another file; a comma too many in the JSON; and the build command
## without the folder's name.

import std/[assertions, json, os, sequtils, strutils]

const folder = "contrib/devcontainer"

proc between(text, before, after: string): string =
  ## The text between the first `before` and the `after` that follows it.
  let at = text.find(before)
  doAssert at >= 0, "not found: " & before.strip
  let start = at + before.len
  let stop = text.find(after, start)
  doAssert stop >= 0, "not closed: " & before.strip
  result = text[start ..< stop]

let
  root = currentSourcePath().parentDir.parentDir
  dir = root / folder
  held = toSeq(walkDir(dir, relative = true)).mapIt(it.path)

doAssert held.len == 3 and "Dockerfile" in held and "devcontainer.json" in held and
  "README.md" in held, folder & " holds " & $held

let
  dockerfile = readFile(dir / "Dockerfile")
  linux = readFile(root / ".github" / "workflows" / "ci.yml").between("\n  linux:\n",
    "\n  container:\n")

for (arg, ci, address) in [
    ("NIM_VERSION", linux.between("nim-version: '", "'"),
      "https://nim-lang.org/download/nim-${NIM_VERSION}-linux_x64.tar.xz"),
    ("ZIG_VERSION", linux.between("mlugg/setup-zig@v2\n        with:\n          version: '", "'"),
      "https://ziglang.org/download/${ZIG_VERSION}/zig-x86_64-linux-${ZIG_VERSION}.tar.xz")]:
  let image = dockerfile.between("\nARG " & arg & "=", "\n")
  doAssert image == ci, arg & ": the Dockerfile has " & image & ", ci.yml's Linux job " & ci
  doAssert address in dockerfile, "the Dockerfile does not download " & address

let config = parseJson(readFile(dir / "devcontainer.json"))
doAssert config{"build", "dockerfile"}.getStr == "Dockerfile",
  "devcontainer.json does not build the Dockerfile"

doAssert readFile(dir / "README.md").splitLines.anyIt(
  it.startsWith("docker build ") and it.endsWith(" " & folder)),
  "the README has no `docker build` command for " & folder
