#!/bin/bash
# 历史评价批量分类，例如：./classify.sh ~/评价导出.xlsx     详见 classify_history.py 开头说明
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u classify_history.py "$@" 2>&1 | tee -a logs/classify.log
