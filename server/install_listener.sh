#!/bin/bash
# 安装常驻服务：接收店长回复、品牌部验收指令，每 10 分钟检查逾期。用法：bash install_listener.sh
cd "$(dirname "$0")" || exit 1
DIR="$(pwd)"; U="$(id -un)"
mkdir -p logs
sudo tee /etc/systemd/system/koubei-listener.service >/dev/null <<UNIT
[Unit]
Description=Koubei assistant listener (DingTalk stream)
After=network-online.target
Wants=network-online.target

[Service]
User=$U
WorkingDirectory=$DIR
ExecStart=$DIR/.venv/bin/python $DIR/tracker.py listen
Restart=always
RestartSec=10
StandardOutput=append:$DIR/logs/listener.log
StandardError=append:$DIR/logs/listener.log

[Install]
WantedBy=multi-user.target
UNIT
sudo systemctl daemon-reload
sudo systemctl enable --now koubei-listener
sleep 5
echo "== 服务状态"
systemctl --no-pager is-active koubei-listener
echo "== 最近日志"
tail -n 8 logs/listener.log
echo ""
echo "看到“执行追踪已启动”就成功了。常用命令："
echo "  查看日志：tail -f $DIR/logs/listener.log   （Ctrl+C 退出查看，不影响服务）"
echo "  重启服务：sudo systemctl restart koubei-listener   （改了 .env 或更新程序后执行）"
