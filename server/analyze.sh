#!/bin/bash
# AI 拆分的调试和重做：./analyze.sh 调试 2026-11-18   |   ./analyze.sh 重新拆分 2026-11-18
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u analyze.py "$@" 2>&1 | tee -a "logs/process_$(date +%Y-%m).log"
