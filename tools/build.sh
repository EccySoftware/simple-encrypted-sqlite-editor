#!/bin/bash
# Build Simple Encrypted SQLite Editor for Linux 64-bit without clicking anything in Xojo.
# Starts Xojo, sends the build over the IDE's /tmp/XojoIDE scripting socket, then closes
# the IDE it started. Close Xojo yourself first: a running copy would build whatever it has open.
# Usage: tools/build.sh [buildType]   (17 = Linux x86 64-bit, the default)
# Set XOJO=/path/to/Xojo if the IDE is not in ~/xojo2025r2.
set -u
HERE="$(cd "$(dirname "$0")/.." && pwd)"
PROJECT="$HERE/SimpleEncryptedSQLiteEditor.xojo_project"
IDE="${XOJO:-$HOME/xojo2025r2/Xojo}"
BUILD_TYPE="${1:-17}"
OUT="$HERE/Builds - SimpleEncryptedSQLiteEditor/Linux 64 bit/SimpleEncryptedSQLiteEditor"

[ -x "$IDE" ] || { echo "Xojo not found at $IDE (set XOJO=/path/to/Xojo)"; exit 1; }
if pgrep -x Xojo >/dev/null; then
  echo "Xojo is already running. Close it first, then run this again."
  exit 1
fi

rm -f /tmp/XojoIDE                        # stale socket from an IDE that was closed or killed
( cd "$(dirname "$IDE")" && exec "$IDE" >/dev/null 2>&1 ) &
IDE_PID=$!              # exec: this is Xojo's own process id

stop_ide() {
  # Ask the IDE to quit through its socket first: force-killing it repeatedly makes Xojo
  # show its License Agreement again on the next start. Only the copy started here is touched.
  python3 -I -c '
import json, socket
s = socket.socket(socket.AF_UNIX); s.settimeout(10); s.connect("/tmp/XojoIDE")
s.sendall(b"{\"protocol\":2}\x00"); s.sendall(json.dumps({"tag": "quit", "script": "QuitIDE(False)"}).encode() + b"\x00")
' 2>/dev/null
  for _ in $(seq 1 20); do kill -0 "$IDE_PID" 2>/dev/null || break; sleep 1; done
  kill "$IDE_PID" 2>/dev/null
  for _ in $(seq 1 10); do kill -0 "$IDE_PID" 2>/dev/null || break; sleep 1; done
  kill -9 "$IDE_PID" 2>/dev/null      # last resort: it sometimes lingers without a window
  sleep 1
  rm -f /tmp/XojoIDE
  rm -rf -- "/tmp/xojo scratch $IDE_PID"
}
trap stop_ide EXIT

# Wait until the IDE accepts connections, then give it time to finish starting
for _ in $(seq 1 90); do
  python3 -I -c 'import socket; s=socket.socket(socket.AF_UNIX); s.connect("/tmp/XojoIDE")' 2>/dev/null && break
  sleep 1
done
sleep 20

rm -rf "$OUT"                             # so an old build is never mistaken for a new one
python3 -I "$HERE/tools/xojo_ide_build.py" "$PROJECT" "$BUILD_TYPE"
if [ "$BUILD_TYPE" = 17 ]; then
  if [ -x "$OUT/SimpleEncryptedSQLiteEditor" ]; then echo "Built: $OUT"; else echo "BUILD FAILED"; exit 1; fi
fi
