#!/bin/bash
# 设置定时任务（会替换本程序以前设置的所有定时任务，不影响服务器上其他定时任务）：
#   每天 早上（默认 09:30）   下载昨天评价 + AI 分析；食品安全立即发
#   每天 下午（默认 14:00）   发当天的中差评待办 + 每日汇总        .env：SEND_TIME=14:00
#   每周一（默认 10:30）      运营总周报、创始人周报              .env：WEEKLY_REPORT_TIME=10:30
#   每周三（默认 14:30）      门店周报                            .env：STORE_REPORT_TIME=14:30
# 用法：./setup_cron.sh 9:30   （早上时间）     ./setup_cron.sh off   取消全部
cd "$(dirname "$0")" || exit 1
DIR="$(pwd)"
TAG="# review-bot"
current="$(crontab -l 2>/dev/null | grep -v "$TAG")"
if [ "$1" = "off" ]; then
  printf '%s\n' "$current" | sed '/^$/d' | crontab -
  echo "✓ 已取消全部定时任务"; exit 0
fi
envget() { grep -E "^$1=" .env 2>/dev/null | tail -1 | cut -d= -f2- | tr -d ' "'; }
hm() {  # 把 9:30 拆成 "30 9"
  if [[ ! "$1" =~ ^([0-9]{1,2}):([0-9]{1,2})$ ]]; then echo "时间格式应为 9:30：$1" >&2; exit 1; fi
  H=$((10#${BASH_REMATCH[1]})); M=$((10#${BASH_REMATCH[2]}))
  if [ "$H" -gt 23 ] || [ "$M" -gt 59 ]; then echo "时间不对：$1" >&2; exit 1; fi
  echo "$M $H"
}
MORNING=$(hm "${1:-9:30}") || exit 1
SEND=$(hm "$(envget SEND_TIME | grep . || echo 14:00)") || exit 1
WEEKLY=$(hm "$(envget WEEKLY_REPORT_TIME | grep . || echo 10:30)") || exit 1
STORE=$(hm "$(envget STORE_REPORT_TIME | grep . || echo 14:30)") || exit 1
{
  printf '%s\n' "$current" | sed '/^$/d'
  echo "$MORNING * * * $DIR/daily.sh >/dev/null 2>&1 $TAG 每日评价下载"
  echo "$SEND * * * $DIR/process.sh --send-queued >/dev/null 2>&1 $TAG 下午发待办"
  echo "$WEEKLY * * 1 $DIR/report.sh 运营总周报 >/dev/null 2>&1; $DIR/report.sh 创始人周报 >/dev/null 2>&1; $DIR/report.sh 知识库待补清单 >/dev/null 2>&1; $DIR/report.sh 门店问题台账 >/dev/null 2>&1; $DIR/report.sh 门店反馈清单 >/dev/null 2>&1 $TAG 周一周报、知识库待补清单、门店问题台账、门店反馈清单"
  echo "$WEEKLY 1 * * $DIR/report.sh 门店绩效 >/dev/null 2>&1 $TAG 每月1日门店绩效初版"
  echo "$WEEKLY 4 * * $DIR/report.sh 门店绩效 --final >/dev/null 2>&1 $TAG 每月4日门店绩效定版"
  echo "$STORE * * 3 $DIR/report.sh 门店周报 >/dev/null 2>&1 $TAG 周三门店周报"
} | crontab -
echo "✓ 已设置定时任务："
crontab -l | grep "$TAG"
echo "  服务器时区：$(timedatectl show -p Timezone --value 2>/dev/null || cat /etc/timezone)（应为 Asia/Shanghai）"
