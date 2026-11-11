#!/bin/bash
# 设置每天定时运行（默认 07:50：下载昨天的评价，然后 AI 分析并派发中差评）。用法：
#   ./setup_cron.sh          每天 07:50
#   ./setup_cron.sh 8:30     每天 08:30
#   ./setup_cron.sh off      取消定时
cd "$(dirname "$0")" || exit 1
DIR="$(pwd)"
TAG="# review-bot 每日评价下载"

current="$(crontab -l 2>/dev/null | grep -v "$TAG")"

if [ "$1" = "off" ]; then
  printf '%s\n' "$current" | sed '/^$/d' | crontab -
  echo "✓ 已取消定时下载"
  exit 0
fi

T="${1:-7:50}"
if [[ ! "$T" =~ ^([0-9]{1,2}):([0-9]{1,2})$ ]]; then echo "时间格式应为 8:30"; exit 1; fi
H=$((10#${BASH_REMATCH[1]})); M=$((10#${BASH_REMATCH[2]}))
if [ "$H" -gt 23 ] || [ "$M" -gt 59 ]; then echo "时间不对：$T"; exit 1; fi

{ printf '%s\n' "$current" | sed '/^$/d'; echo "$M $H * * * $DIR/daily.sh >/dev/null 2>&1 $TAG"; } | crontab -
printf "✓ 已设置：每天 %02d:%02d 自动下载昨天的评价，并处理中差评\n" "$H" "$M"
echo "  服务器时区：$(timedatectl show -p Timezone --value 2>/dev/null || cat /etc/timezone)"
echo "  （如果不是 Asia/Shanghai，时间会对不上，执行 sudo timedatectl set-timezone Asia/Shanghai）"
crontab -l | grep "$TAG"
