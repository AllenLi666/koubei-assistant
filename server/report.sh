#!/bin/bash
# 周报：./report.sh 门店周报 | 运营总周报 | 创始人周报 | 全部   [--week 2026-11-09] [--print]
cd "$(dirname "$0")" || exit 1
mkdir -p logs
.venv/bin/python -u reports.py "$@" 2>&1 | tee -a "logs/report_$(date +%Y-%m).log"
