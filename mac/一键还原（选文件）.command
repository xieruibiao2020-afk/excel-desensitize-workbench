#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
echo "=== AI成品表格一键还原（Mac） ==="
python3 "$DIR/scripts/restore_launcher.py" "$@"
