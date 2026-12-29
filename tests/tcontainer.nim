## Keeps the Nim downloads in CI and the contributor image in sync. Both sources for each
## archive must use the same SHA-256. The Dockerfile also records the pins used by CI alone.
## The README files and the architecture page name the version from those pins.
## Saw fail first on the workflow before it had the shared pins. Then changed one digit of
## each pin in either file, lengthened a checksum in both, changed each URL, removed each
## checksum check, restored setup-nim-action in each job, and restored 2.4.2 in each README
## mention. The checkout version check also failed with the sentence missing from architecture.md.
## Saw fail first with the Nim fetch moved after `apt-get purge` in the Dockerfile:
## `fetch_before_purge` failed. Restored, it passed.

import std/[assertions, os, strutils]

const
  Primary = "https://nim-lang.org/download/nim-${NIM_VERSION}"
  Mirror =
    "https://github.com/nim-lang/nightlies/releases/download/" &
    "${NIM_NIGHTLY}/nim-${NIM_VERSION}"
  Checked = " | sha256sum --check --strict - && return 0"

proc setting(text, start: string): string =
  ## Reads the first setting with this prefix, stripping whitespace and quotes.
  result = ""
  for line in text.splitLines:
    if line.startsWith(start):
      result = line.substr(start.len).strip(chars = {' ', '\'', '"'})
      break

proc addresses(text: string): seq[string] =
  ## Collects the quoted Nim download URLs in source order.
  result = @[]
  for part in text.split('"'):
    if part.startsWith("https://") and "/nim-${NIM_VERSION}" in part:
      result.add part

let
  root = currentSourcePath().parentDir.parentDir
  folder = root / "contrib" / "devcontainer"
  dockerfile = readFile(folder / "Dockerfile").replace("\r\n", "\n")
  ci = readFile(root / ".github" / "workflows" / "ci.yml").replace("\r\n", "\n")

block pins:
  for name in [
    "NIM_VERSION", "NIM_NIGHTLY", "NIM_SHA256_LINUX_X64", "NIM_SHA256_WINDOWS_X64"
  ]:
    let
      image = dockerfile.setting("ARG " & name & "=")
      workflow = ci.setting("  " & name & ": ")
    doAssert image.len > 0 and image == workflow,
      name & ": ci.yml has " & workflow & ", the Dockerfile has " & image
    if name.startsWith("NIM_SHA256_"):
      doAssert image.len == 64 and image.allCharsInSet(HexDigits),
        name & " is not a SHA-256: " & image

block downloads:
  for line in ci.splitLines:
    if not line.strip.startsWith("#"):
      doAssert "setup-nim-action" notin line and "nim-version:" notin line,
        "ci.yml gets Nim in another way: " & line.strip

  let steps = ci.split("- name: Nim\n")
  doAssert steps.len == 3, "ci.yml must have two steps named Nim"
  let
    linux = steps[1].split("\n      - ")[0]
    windows = steps[2].split("\n      - ")[0]
    linuxUrls = @[Primary & "-${a}.tar.xz", Mirror & "-${a}.tar.xz"]
    windowsUrls = @[Primary & "_x64.zip", Mirror & "-windows_x64.zip"]
  doAssert dockerfile.addresses == linuxUrls and linux.addresses == linuxUrls and
    windows.addresses == windowsUrls and ci.addresses == linuxUrls & windowsUrls,
    "the Nim download URLs must list nim-lang.org, then the matching GitHub archive"

  for (where, body, check) in [
    ("Dockerfile", dockerfile, "echo \"$NIM_SHA256_LINUX_X64  $f\""),
    ("Linux step", linux, "echo \"$NIM_SHA256_LINUX_X64  $f\""),
    ("Windows step", windows, "echo \"$NIM_SHA256_WINDOWS_X64 *$f\""),
  ]:
    doAssert check & Checked in body, where & " does not check the Nim archive"

block fetch_before_purge:
  let
    fetch = dockerfile.find(Primary & "-${a}.tar.xz")
    purge = dockerfile.find("apt-get purge")
  doAssert fetch >= 0 and purge >= 0,
    "the Dockerfile must fetch Nim and purge curl and xz-utils"
  doAssert fetch < purge,
    "the Dockerfile purges curl and xz-utils before it fetches Nim"

block documented_version:
  let nim = dockerfile.setting("ARG NIM_VERSION=")
  for (path, mention) in [
    ("README.md", "Nim " & nim & ", the version nimvba is tested with"),
    ("docs" / "architecture.md", "From a fresh checkout, use Nim " & nim & " and Git."),
    ("contrib/devcontainer/README.md", "Nim " & nim & ", with Nimble"),
  ]:
    doAssert mention in readFile(root / path), path & " does not name " & mention
