#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
if [ -x "$DIR/runtime/python-mac/bin/python3" ]; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
else
  PY_BIN="python3"
fi
echo "=== AI成品表格一键还原（Mac） ==="
"$PY_BIN" "$DIR/scripts/restore_launcher.py" "$@"
