#!/bin/bash
# 每日早上：下载昨天的评价 → AI 拆分、分流；食品安全立即发，其余中差评排队到下午发（定时任务调用这个）
cd "$(dirname "$0")" || exit 1
./run.sh "$@" && ./process.sh --queue "$@"
