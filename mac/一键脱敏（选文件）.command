#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
echo "=== 财务表格一键脱敏（Mac） ==="
python3 "$DIR/scripts/gui_launcher.py" "$@"
