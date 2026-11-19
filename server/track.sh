#!/bin/bash
# 执行追踪的命令入口，例如：
#   ./track.sh 状态 379        ./track.sh 模拟逾期 379 25        ./track.sh tick        ./track.sh 待验收
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u tracker.py "$@"
