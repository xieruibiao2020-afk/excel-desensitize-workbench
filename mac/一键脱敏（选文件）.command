#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
if [ -x "$DIR/runtime/python-mac/bin/python3" ]; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
else
  PY_BIN="python3"
fi
echo "=== 财务表格一键脱敏（Mac） ==="
"$PY_BIN" "$DIR/scripts/gui_launcher.py" "$@"
