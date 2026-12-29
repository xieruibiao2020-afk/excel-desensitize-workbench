#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
if [ -x "$DIR/runtime/python-mac/bin/python3" ]; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
else
  PY_BIN="python3"
fi
echo "=== 财务脱敏中转站 · 双向自动监控（Mac） ==="
"$PY_BIN" "$DIR/scripts/folder_watcher.py" "$@"
