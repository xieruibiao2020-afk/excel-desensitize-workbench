#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
echo "=== 本地表格双向脱敏与还原工作台 v3.0（Mac · 仅本机 127.0.0.1） ==="
python3 "$DIR/scripts/workbench_server.py" "$@"
