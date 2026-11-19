#!/bin/bash
# 中差评 AI 分析 + 派发 + 执行台账。用法同 phase1.py，例如：
#   ./process.sh                     处理昨天
#   ./process.sh --date 2026-11-09   处理某一天
#   ./process.sh --dry-run           只预览，不发送
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u phase1.py "$@" 2>&1 | tee -a "logs/process_$(date +%Y-%m).log"
exit "${PIPESTATUS[0]}"
