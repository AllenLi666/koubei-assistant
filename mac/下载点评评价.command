#!/bin/bash
# 双击运行：下载美团经营宝的点评 + 美团评价（全部门店）
cd "$(dirname "$0")" || exit 1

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

echo "════════════════════════════════════════"
echo "  美团经营宝 · 点评+美团评价一键下载（全部门店）"
echo "════════════════════════════════════════"
echo "  直接回车         = 下载昨天"
echo "  输入 11-05       = 下载某一天（也可写 2026-11-05、1105）"
echo "  输入 11-01~11-07 = 下载一段时间（最长 90 天）"
echo "  输入 近7天       = 最近 7 天（截至昨天）"
echo ""

D=""
read -r -p "请输入日期： " D
D="$(echo "$D" | tr -d '[:space:]')"

echo ""
if [ -n "$D" ]; then
  "$NODE_BIN" 一键下载点评评价.mjs --date "$D" "$@"
else
  "$NODE_BIN" 一键下载点评评价.mjs "$@"
fi
CODE=$?

echo ""
if [ $CODE -eq 0 ]; then
  echo "完成。文件在 ~/Downloads/点评美团评价/ 下。"
else
  echo "执行失败，请把上面的报错发给技术同学。"
fi
echo ""
read -n 1 -s -r -p "按任意键关闭窗口…"
echo
