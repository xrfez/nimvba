#!/bin/sh
# Build NimProbe.dll and call every export under Wine.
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
dll="$root/examples/probe/NimProbe.dll"
win=$(printf 'Z:%s' "$dll" | sed 's#/#\\#g')
export WINEPREFIX="$root/.scratch/wineprefix"
export WINEDEBUG="${WINEDEBUG:--all}"
timeout 90 wine examples/probe/call_probe.exe "$win"
