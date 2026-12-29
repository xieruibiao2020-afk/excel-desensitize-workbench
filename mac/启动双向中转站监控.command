#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true
if [ -x "$DIR/runtime/python-mac/bin/python3" ] && "$DIR/runtime/python-mac/bin/python3" -c "pass" >/dev/null 2>&1; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
elif command -v python3 >/dev/null 2>&1 && python3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 9) else 1)" >/dev/null 2>&1; then
  PY_BIN="python3"
else
  echo "[提示] 未检测到与本机芯片匹配的运行环境。老款 Intel 苹果电脑请下载 Excel-Desensitize-Mac-Intel.zip。"
  exit 1
fi
echo "=== 脱敏中转站 · 双向自动监控（Mac） ==="
"$PY_BIN" "$DIR/scripts/folder_watcher.py" "$@"
