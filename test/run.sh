#!/bin/sh
# Run the BMS script tests on Linux with Wine's VBScript engine, in Docker.
#   test/run.sh                     test the scripts in this repo
#   test/run.sh /path/general.txt   test another copy of general
here=$(cd "$(dirname "$0")" && pwd)
general=${1:-$here/../general.vbs}
docker image inspect bms-vbs-test >/dev/null 2>&1 || docker build -t bms-vbs-test "$here" || exit 2
tmp=$(mktemp -d) || exit 2
trap 'rm -rf "$tmp"' EXIT
for f in "$here/page.vbs" "$general" "$here/../outsideTemp_OnLoad.vbs" "$here/../outsideTemp_OnUpdate.vbs" "$here/cases.vbs"; do
	cat "$f" || exit 2
	printf '\r\n'
done > "$tmp/all.vbs"
chmod 755 "$tmp"
docker run --rm --network none -v "$tmp:/t:ro" bms-vbs-test wine cscript //nologo 'Z:\t\all.vbs' 2>"$tmp/err" | tr -d '\r' | tee "$tmp/out"
# Wine exits 0 even when a script dies part way, so only the last line counts.
grep -q '^DONE: ' "$tmp/out" || { echo "STOPPED: a script error ended the run before the last test"; cat "$tmp/err"; exit 1; }
grep -q '^DONE: .* 0 failed$' "$tmp/out"
