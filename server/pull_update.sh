#!/bin/bash
# 从 GitHub 拉取最新代码并更新到运行目录。用法：bash ~/koubei-assistant/server/pull_update.sh
# 只覆盖程序文件，不动 .env、data/、config/、chrome-profile/、logs/
REPO="$(cd "$(dirname "$0")/.." && pwd)"
TARGET="${1:-$HOME/review-bot}"
[ -d "$TARGET" ] || { echo "找不到运行目录 $TARGET"; exit 1; }
[ "$REPO/server" = "$TARGET" ] && { echo "请在克隆下来的仓库里运行，不要在运行目录里运行"; exit 1; }
echo "== 1/3 从 GitHub 拉取最新代码"
cd "$REPO" || exit 1
git pull --ff-only || { echo "✗ 拉取失败，没有做任何改动。请把上面的报错截图发出来"; exit 1; }
echo "   当前版本：$(git log -1 --format='%h %s')"
echo "== 2/3 复制程序文件到 $TARGET"
cp server/*.py server/*.sh server/.env.example server/使用说明.md "$TARGET"/ || exit 1
chmod +x "$TARGET"/*.sh
if [ -f knowledge/知识库.xlsx ]; then
  mkdir -p "$TARGET/config"
  if [ -f "$TARGET/config/知识库.xlsx" ] && ! cmp -s knowledge/知识库.xlsx "$TARGET/config/知识库.xlsx"; then
    cp "$TARGET/config/知识库.xlsx" "$TARGET/config/知识库_备份_$(date +%m%d_%H%M).xlsx"
    echo "   服务器上原来的知识库已备份"
  fi
  cp knowledge/知识库.xlsx "$TARGET/config/知识库.xlsx" && echo "   知识库已更新为 GitHub 上的版本"
fi
echo "== 3/3 执行更新"
cd "$TARGET" && bash update.sh
