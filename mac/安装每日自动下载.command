#!/bin/bash
# 双击运行：设置每天定时自动下载昨天的点评 + 美团评价
cd "$(dirname "$0")" || exit 1
DIR="$(pwd)"

NODE_BIN="$(command -v node)"
if [ -z "$NODE_BIN" ]; then
  for c in /opt/homebrew/bin/node /usr/local/bin/node "$HOME/.nvm/versions/node"/*/bin/node; do
    [ -x "$c" ] && NODE_BIN="$c" && break
  done
fi
if [ -z "$NODE_BIN" ]; then
  echo "找不到 node，请先安装 Node.js 22+"
  read -n 1 -s -r -p "按任意键关闭…"; echo; exit 1
fi
if [ ! -f "$DIR/一键下载点评评价.mjs" ]; then
  echo "找不到 一键下载点评评价.mjs，请把本文件和它放在同一个文件夹里。"
  read -n 1 -s -r -p "按任意键关闭…"; echo; exit 1
fi

LABEL="com.dashu.review-download"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
LOG_DIR="$HOME/Downloads/点评美团评价/日志"
mkdir -p "$LOG_DIR" "$HOME/Library/LaunchAgents"

echo "════════════════════════════════════════"
echo "  设置每日自动下载（点评 + 美团评价，昨天）"
echo "════════════════════════════════════════"
echo "  直接回车 = 每天 08:00"
echo "  也可以输入其他时间，例如 7:30"
echo ""
read -r -p "每天几点运行？ " T
T="$(echo "$T" | tr -d '[:space:]' | tr '：' ':')"
[ -z "$T" ] && T="8:00"

if [[ "$T" =~ ^([0-9]{1,2})(:([0-9]{1,2}))?$ ]]; then
  H=$((10#${BASH_REMATCH[1]}))
  M=$((10#${BASH_REMATCH[3]:-0}))
else
  echo "看不懂「$T」，请输入类似 8:00 或 7:30 的时间。"
  read -n 1 -s -r -p "按任意键关闭…"; echo; exit 1
fi
if [ "$H" -gt 23 ] || [ "$M" -gt 59 ]; then
  echo "时间不对：$T"
  read -n 1 -s -r -p "按任意键关闭…"; echo; exit 1
fi

xml() { printf '%s' "$1" | sed -e 's/&/\&amp;/g' -e 's/</\&lt;/g' -e 's/>/\&gt;/g'; }

cat > "$PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>$LABEL</string>
  <key>ProgramArguments</key>
  <array>
    <string>$(xml "$NODE_BIN")</string>
    <string>$(xml "$DIR/一键下载点评评价.mjs")</string>
  </array>
  <key>WorkingDirectory</key><string>$(xml "$DIR")</string>
  <key>StartCalendarInterval</key>
  <dict>
    <key>Hour</key><integer>$H</integer>
    <key>Minute</key><integer>$M</integer>
  </dict>
  <key>EnvironmentVariables</key>
  <dict>
    <key>PATH</key><string>$(xml "$(dirname "$NODE_BIN")"):/usr/local/bin:/opt/homebrew/bin:/usr/bin:/bin</string>
  </dict>
  <key>StandardOutPath</key><string>$(xml "$LOG_DIR/自动下载.log")</string>
  <key>StandardErrorPath</key><string>$(xml "$LOG_DIR/自动下载.log")</string>
</dict>
</plist>
EOF

launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null
if ! launchctl bootstrap "gui/$(id -u)" "$PLIST"; then
  echo "安装失败，请把上面的报错发给技术同学。"
  read -n 1 -s -r -p "按任意键关闭…"; echo; exit 1
fi

printf -v HM "%02d:%02d" "$H" "$M"
echo ""
echo "✓ 已设置：每天 $HM 自动下载昨天的评价"
echo "  文件保存在：~/Downloads/点评美团评价/"
echo "  运行日志在：~/Downloads/点评美团评价/日志/自动下载.log"
echo ""
echo "注意：到时间时 Mac 要开着，Chrome 要开着并已登录经营宝。"
echo "      如果 Mac 正在睡眠，会在唤醒后补跑。"
echo ""
read -r -p "要不要现在立即测试运行一次？(y/N) " NOW
if [[ "$NOW" =~ ^[Yy] ]]; then
  echo "已触发，约 30 秒后查看日志……"
  launchctl kickstart -k "gui/$(id -u)/$LABEL"
  sleep 30
  echo "──────── 日志最后 15 行 ────────"
  tail -n 15 "$LOG_DIR/自动下载.log"
fi
echo ""
read -n 1 -s -r -p "按任意键关闭窗口…"
echo
