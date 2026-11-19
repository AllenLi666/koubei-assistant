#!/bin/bash
# 知识库效果对比，详见 kb_compare.py 开头说明
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u kb_compare.py "$@" 2>&1 | tee -a logs/kb_compare.log
