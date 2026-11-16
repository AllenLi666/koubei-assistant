#!/bin/bash
# 一键安装：在服务器上执行  bash install.sh
# 只安装到本目录 + 系统的虚拟显示器/浏览器依赖，不改动票据平台。
set -e
cd "$(dirname "$0")"
DIR="$(pwd)"
echo "== 安装目录：$DIR"

echo "== 1/5 安装系统组件（虚拟显示器、Python 虚拟环境、中文字体）"
sudo apt-get update -y
sudo apt-get install -y xvfb python3-venv fonts-wqy-microhei

echo "== 2/5 创建独立的 Python 环境"
[ -d .venv ] || python3 -m venv .venv
.venv/bin/pip install -q -U pip -i https://mirrors.aliyun.com/pypi/simple/
.venv/bin/pip install -q playwright openpyxl dingtalk-stream -i https://mirrors.aliyun.com/pypi/simple/

echo "== 3/5 安装浏览器依赖库"
sudo "$DIR/.venv/bin/python" -m playwright install-deps chromium

echo "== 4/5 下载浏览器（Chromium，约 150MB）"
if ! .venv/bin/python -m playwright install chromium; then
  echo "   官方源下载失败，改用国内镜像重试…"
  PLAYWRIGHT_DOWNLOAD_HOST=https://cdn.npmmirror.com/binaries/playwright \
    .venv/bin/python -m playwright install chromium
fi

echo "== 5/5 准备配置和目录"
mkdir -p data logs chrome-profile config
if [ ! -f .env ]; then cp .env.example .env; fi
chmod 600 .env
chmod 700 chrome-profile
chmod +x *.sh

echo ""
echo "✓ 安装完成。下一步："
echo "  1) 编辑配置：nano $DIR/.env   （填 AppKey、AppSecret、你的手机号）"
echo "  2) 测试钉钉：$DIR/run.sh --test-notify"
echo "  3) 首次登录：$DIR/run.sh --login"
