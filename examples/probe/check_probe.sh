#!/bin/sh
# Build the probe DLLs and call every export of both 64-bit ones under Wine.
set -eu
cd "$(dirname "$0")/../.."
root=$(pwd)
tmp="$root/.scratch/tmp"
mkdir -p "$tmp"
export XDG_CACHE_HOME="$root/.nimcache"
export TMPDIR="$tmp"
export TEMP="$tmp"
export TMP="$tmp"
nim probeDll
zig cc -target x86_64-windows-gnu -o examples/probe/call_probe.exe \
  examples/probe/call_probe.c -lole32 -loleaut32
export WINEPREFIX="$root/.scratch/wineprefix"
export WINEDEBUG="${WINEDEBUG:--all}"
for pair in NimProbe.dll:pong NimProbeNext.dll:pong-next; do
  dll="$root/examples/probe/${pair%:*}"
  win=$(printf 'Z:%s' "$dll" | sed 's#/#\\#g')
  timeout 90 wine examples/probe/call_probe.exe "$win" "${pair#*:}"
done
