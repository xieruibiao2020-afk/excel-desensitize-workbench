#!/bin/bash
DIR="$(cd "$(dirname "$0")/.." && pwd)"
echo "=== 财务脱敏中转站 · 双向自动监控（Mac） ==="
python3 "$DIR/scripts/folder_watcher.py" "$@"
