#!/bin/bash
# 运行下载（定时任务也调用这个）。用法同 review_bot.py，例如：
#   ./run.sh               下载昨天
#   ./run.sh --login       只完成登录
#   ./run.sh --date 近7天
cd "$(dirname "$0")" || exit 1
mkdir -p logs
LOG="logs/run_$(date +%Y-%m).log"
# 在虚拟显示器里运行浏览器；同时输出到屏幕和日志
xvfb-run -a --server-args="-screen 0 1366x900x24" .venv/bin/python review_bot.py "$@" 2>&1 | tee -a "$LOG"
exit "${PIPESTATUS[0]}"
