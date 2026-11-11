#!/bin/bash
# 每日任务：先下载昨天的评价，成功后再做中差评处理（定时任务调用这个）
cd "$(dirname "$0")" || exit 1
./run.sh "$@" && ./process.sh "$@"
