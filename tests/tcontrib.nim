## Guard test for `contrib/devcontainer/`, read as text, without Docker: the folder holds its
## three files; the Dockerfile downloads the Zig and nph versions that the Linux job of
## `.github/workflows/ci.yml` uses and installs every program the suite starts by name that
## the image must provide, and 64-bit Wine, and no Clang; the workflow's `container` job builds
## the image from the folder and runs `nim test all` and `nim winRelease` in it;
## `devcontainer.json` is JSON and names the Dockerfile; and the folder's README gives a
## `docker build` command for the folder, lists no Clang and says that `nim asan` needs Clang,
## which the image leaves out. The Dockerfile creates Wine's private runtime directory for
## the image user. `/run/user` is mode 1777 and root-owned. The image configures Git to trust
## root-owned Windows mounts before switching to its user.
## The top-level `postStartCommand` creates `/run/user/$(id -u)` mode 0700 when it is missing.
## The README says the image makes `/run/user/1000` for `ubuntu` at build time, and the
## devcontainer's start makes `/run/user/<uid>` for the current uid if it is missing; a plain
## `docker run --user <other uid>` does not. The text checks pin the exact text; the hook is
## read from the parsed JSON.
## Saw fail first: without the folder, "contrib/devcontainer holds @[]". Then, one at a time:
## a fourth file in the folder; the Dockerfile's `ZIG_VERSION` and the version in ci.yml
## changed alone; a version written into a download address;
## `"dockerfile"` naming another file; a comma too many in the JSON; the build command
## without the folder's name; `clang` added back to the apt line ("the Dockerfile installs
## clang"); the README's sentence on `nim asan` removed ("the README does not say ...");
## the README's list naming Clang again ("the README lists Clang ..."); `wine64` removed from
## the apt line ("the Dockerfile does not install wine64"); in the `container` job, the old
## `--user "$(id -u):$(id -g)"`, the bind mount `-v "$GITHUB_WORKSPACE:/work"` and
## `-e HOME=/tmp/home` each put back alone ("ci.yml's container job holds `--user`", "...
## `GITHUB_WORKSPACE:`", "... `HOME=`"; all three failed on the file before this change); and
## each of its build line, its `nim test all` line and its `nim winRelease` line deleted alone
## ("ci.yml's container job does not ..."). The runtime directory check fails when the
## Dockerfile's `RUN install -d` instruction is missing. With the `1777` line removed,
## "the Dockerfile does not make /run/user mode 1777 and root-owned". With the
## `postStartCommand` key moved under `customizations`, "devcontainer.json has no top-level
## postStartCommand creating /run/user/$(id -u) mode 0700 when absent". With the README
## sentence back to a private directory for any uid, "the README does not say the image
## makes /run/user/1000 for ubuntu at build time".
## The Git check fails when safe.directory is missing or moved after USER. Changing the
## Dockerfile's nph checksum alone gives "ci.yml and the Dockerfile use different nph checksums".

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

proc installedPrograms(text: string): seq[string] =
  ## Programs the image puts on PATH: apt names that stay, downloads, and Nim's tools.
  let apt = text.between("apt-get install -y --no-install-recommends \\\n", " \\\n &&")
  for word in apt.splitWhitespace:
    let name = word.strip(chars = {'\\'})
    if name.len > 0:
      result.add name
  if "/opt/nim/bin/nim /opt/nim/bin/nimble" in text:
    result.add "nim"
  if "zig-x86_64-linux-${ZIG_VERSION}.tar.xz" in text:
    result.add "zig"
  if "/opt/nim/bin/nimble" in text:
    result.add "nimble"
  if "/tmp/nph.tar.gz -C /usr/local/bin" in text:
    result.add "nph"

let
  root = currentSourcePath().parentDir.parentDir
  dir = root / folder
  held = toSeq(walkDir(dir, relative = true)).mapIt(it.path)

doAssert held.len == 3 and "Dockerfile" in held and "devcontainer.json" in held and
  "README.md" in held, folder & " holds " & $held

let
  dockerfile = readFile(dir / "Dockerfile")
  workflow = readFile(root / ".github" / "workflows" / "ci.yml")
  linux = workflow.between("\n  linux:\n", "\n  container:\n")
  container = workflow.between("\n  container:\n", "\n  windows:\n")

let imageUser = dockerfile.between("\nUSER ", "\n")
let runtimeDir =
  "RUN install -d -m 0700 -o " & imageUser & " -g \"$(id -g " & imageUser &
  ")\" \"/run/user/$(id -u " & imageUser & ")\""
let beforeUser = dockerfile.split("\nUSER ", maxsplit = 1)[0] & "\n"
doAssert "\n" & runtimeDir & "\n" in beforeUser,
  "the Dockerfile does not create /run/user/<uid> owned by the image user with mode 0700"
doAssert "\nRUN git config --system --add safe.directory '*'\n" in beforeUser,
  "the Dockerfile does not configure Git to trust Windows mounts before USER"
const runtimeParent = "RUN install -d -m 1777 -o root -g root /run/user"
doAssert "\n" & runtimeParent & "\n" in dockerfile,
  "the Dockerfile does not make /run/user mode 1777 and root-owned"

for (arg, ci, address) in [
  (
    "ZIG_VERSION",
    linux.between("mlugg/setup-zig@v2\n        with:\n          version: '", "'"),
    "https://ziglang.org/download/${ZIG_VERSION}/zig-x86_64-linux-${ZIG_VERSION}.tar.xz",
  ),
  (
    "NPH_VERSION",
    linux.between("NPH_VERSION: '", "'"),
    "https://github.com/arnetheduck/nph/releases/download/v${NPH_VERSION}/nph-linux_x64.tar.gz",
  ),
]:
  let image = dockerfile.between("\nARG " & arg & "=", "\n")
  doAssert image == ci,
    arg & ": the Dockerfile has " & image & ", ci.yml's Linux job " & ci
  doAssert address in dockerfile, "the Dockerfile does not download " & address

let nphSum = dockerfile.between("\nARG NPH_SHA256=", "\n")
doAssert nphSum == linux.between("NPH_SHA256: '", "'"),
  "ci.yml and the Dockerfile use different nph checksums"

let devcontainer = readFile(dir / "devcontainer.json")
let config = parseJson(devcontainer)
doAssert config{"build", "dockerfile"}.getStr == "Dockerfile",
  "devcontainer.json does not build the Dockerfile"
const postStart =
  "if [ ! -d /run/user/$(id -u) ]; then mkdir -m 0700 /run/user/$(id -u); fi"
doAssert config{"postStartCommand"}.getStr == postStart,
  "devcontainer.json has no top-level postStartCommand creating /run/user/$(id -u) " &
    "mode 0700 when absent"

let readme = readFile(dir / "README.md")
doAssert readme.splitLines.anyIt(
  it.startsWith("docker build ") and it.endsWith(" " & folder)
), "the README has no `docker build` command for " & folder
const asanSentence =
  "The image runs `nim test all`. The sanitizer run, `nim asan`, needs " &
  "Clang with its AddressSanitizer runtime, which the image leaves out."
doAssert asanSentence in readme.splitWhitespace.join(" "),
  "the README does not say: " & asanSentence
const runtimeSentence =
  "The image makes `/run/user/1000` for `ubuntu` at build time, and " &
  "the devcontainer's start makes `/run/user/<uid>` for the current uid if it is missing " &
  "(a plain `docker run --user <other uid>` does not), so Wine can use it."
doAssert runtimeSentence in readme.splitWhitespace.join(" "),
  "the README does not say the image makes /run/user/1000 for ubuntu at build time"
let listed = readme.between("## What the image contains\n", "\n## ").splitLines
doAssert not listed.anyIt(it.startsWith("- ") and "clang" in it.toLowerAscii),
  "the README lists Clang among the image's contents"

# The programs the suite starts by name, and `wine64`, without which Wine runs no 64-bit program.
const needed =
  ["gcc", "git", "nim", "nimble", "nph", "python3", "wine", "wine64", "zig"]
var missing: seq[string]
let have = installedPrograms(dockerfile)
doAssert "clang" notin have, "the Dockerfile installs clang"
for name in needed:
  if name notin have:
    missing.add name
doAssert missing.len == 0, "the Dockerfile does not install " & missing.join(", ")

# The commands of the container job's `run:` lines, so a line commented out does not count.
let runs = container.splitLines.mapIt(it.strip).filterIt(it.startsWith("run: ")).mapIt(
    it.substr("run: ".len)
  )
doAssert runs.anyIt(it.startsWith("docker build ") and it.endsWith(" " & folder)),
  "ci.yml's container job does not build the image from " & folder
for command in ["nim test all", "nim winRelease"]:
  doAssert runs.anyIt((it & " ").startsWith("docker exec dev " & command & " ")),
    "ci.yml's container job does not run `" & command & "` in the image"

# The job runs as the image's own user on a copy of the checkout: no `--user`, no bind mount of
# the workspace, no HOME override.
for banned in ["--user", "GITHUB_WORKSPACE:", "HOME="]:
  doAssert banned notin container, "ci.yml's container job holds `" & banned & "`"

# `docker run -w /work` creates a missing /work itself, so a later plain `mkdir /work` fails with
# "File exists": the job must say `mkdir -p`. (Checked by putting the plain form back.)
doAssert "mkdir /work" notin container,
  "ci.yml's container job runs a plain `mkdir /work`"
doAssert "mkdir -p /work" in container,
  "ci.yml's container job does not run `mkdir -p /work`"
