#!/bin/bash
# 第一期更新：在已安装的目录里执行  bash update.sh
cd "$(dirname "$0")" || exit 1
echo "== 1/4 安装新增的 Python 组件"
.venv/bin/pip install -q openpyxl dingtalk-stream -i https://mirrors.aliyun.com/pypi/simple/ || exit 1
echo "== 2/4 补充 .env 新配置项（已有的不改）"
add() { grep -q "^$1=" .env || { printf '%s\n' "$2" >> .env; echo "   + $1"; }; }
grep -q "第一期配置" .env || printf '\n# ---- 第一期配置 ----\n' >> .env
add DASHSCOPE_API_KEY "DASHSCOPE_API_KEY="
add AI_MODEL "AI_MODEL=qwen-plus"
add DISPATCH_MODE "DISPATCH_MODE=test"
add STORE_ROSTER "STORE_ROSTER="
add DINGTALK_GROUP_WEBHOOK "DINGTALK_GROUP_WEBHOOK="
add DINGTALK_GROUP_SECRET "DINGTALK_GROUP_SECRET="
add DINGTALK_LOGIN_MOBILES "DINGTALK_LOGIN_MOBILES="
add DISPATCH_CHANNEL "DISPATCH_CHANNEL=private"
add DINGTALK_REVIEWER_MOBILES "DINGTALK_REVIEWER_MOBILES="
add CC_MOBILES "CC_MOBILES="
add KB_ENABLED "KB_ENABLED=1"
add MID_REVIEW_MODE "MID_REVIEW_MODE=weekly"
add SEND_TIME "SEND_TIME=14:00"
add WEEKLY_REPORT_TIME "WEEKLY_REPORT_TIME=10:30"
add STORE_REPORT_TIME "STORE_REPORT_TIME=14:30"
chmod 600 .env
echo "== 3/4 准备目录和脚本权限"
mkdir -p config
chmod +x *.sh
echo "== 4/4 定时任务改为：下载 + 处理中差评"
./setup_cron.sh "$(crontab -l 2>/dev/null | awk '/review-bot.*daily.sh/{printf "%d:%02d", $2, $1; exit}' | grep . || echo 9:30)"
if systemctl list-unit-files 2>/dev/null | grep -q koubei-listener; then
  echo "== 重启执行追踪服务"; sudo systemctl restart koubei-listener
fi
echo ""
echo "✓ 更新完成。常用验证命令（在 ~/review-bot 下）："
echo "  ./process.sh --date 11-18 --queue          模拟早上：只发食品安全，其余排队"
echo "  ./process.sh --date 11-18 --send-queued    模拟下午：发排队的待办 + 汇总"
echo "  ./report.sh 全部 --print                    预览上周的三类周报（不发送）"
grep -q "^DASHSCOPE_API_KEY=." .env || echo "  ⚠ .env 里 DASHSCOPE_API_KEY 还没填（阿里云百炼 API Key）"
