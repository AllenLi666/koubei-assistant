#!/bin/bash
# 双击运行：取消每日自动下载
LABEL="com.dashu.review-download"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"

launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null
if [ -f "$PLIST" ]; then
  mv "$PLIST" "$PLIST.disabled"
  echo "✓ 已取消每日自动下载。已下载的评价文件不受影响。"
else
  echo "当前没有设置每日自动下载，无需取消。"
fi
echo ""
read -n 1 -s -r -p "按任意键关闭窗口…"
echo
