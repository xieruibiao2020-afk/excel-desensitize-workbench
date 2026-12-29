#!/bin/bash
DIR="$(cd "$(dirname "$0")" && pwd)"
# 若首次从浏览器/聊天工具下载解压带 macOS 隔离标记，自动清理同目录便携运行时标记
xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true
if [ -x "$DIR/runtime/python-mac/bin/python3" ] && "$DIR/runtime/python-mac/bin/python3" -c "pass" >/dev/null 2>&1; then
  PY_BIN="$DIR/runtime/python-mac/bin/python3"
elif command -v python3 >/dev/null 2>&1 && python3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 9) else 1)" >/dev/null 2>&1; then
  if [ -x "$DIR/runtime/python-mac/bin/python3" ]; then
    echo "[兼容提示] 当前内置 Mac 引擎与本机芯片架构不同，已自动切换使用本机系统 Python3 运行。"
  fi
  PY_BIN="python3"
else
  echo "[提示] 未检测到与本机芯片匹配的运行环境。若您使用的是老款 Intel 芯片苹果电脑，请下载 Excel-Desensitize-Mac-Intel.zip 免装包。"
  exit 1
fi
echo "=== 本地表格双向脱敏与还原工作台 v3.2（Mac · 仅本机 127.0.0.1） ==="
"$PY_BIN" "$DIR/scripts/workbench_server.py" "$@"
