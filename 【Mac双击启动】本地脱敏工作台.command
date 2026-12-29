#!/bin/bash
DIR="$(cd "$(dirname "$0")" && pwd)"
# 若首次从浏览器下载解压带 macOS 隔离标记，自动清理同目录便携运行时标记
xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true
if [ -x "$DIR/runtime/python-mac/bin/python3" ]; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
else
  PY_BIN="python3"
fi
echo "=== 本地表格双向脱敏与还原工作台 v3.2（Mac · 仅本机 127.0.0.1） ==="
"$PY_BIN" "$DIR/scripts/workbench_server.py" "$@"
