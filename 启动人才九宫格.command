#!/bin/bash
cd "$(dirname "$0")" || exit 1

PORT=8770
HOST=127.0.0.1

echo "正在检查 Python 3..."
if ! command -v python3 >/dev/null 2>&1; then
  echo "未检测到 python3。请先安装 Python 3。"
  echo "下载地址：https://www.python.org/downloads/macos/"
  echo
  read -n 1 -s -r -p "按任意键退出"
  exit 1
fi

while lsof -ti tcp:"${PORT}" >/dev/null 2>&1; do
  PORT=$((PORT + 1))
done

local_ip=$(ipconfig getifaddr en0 2>/dev/null)
if [ -z "${local_ip}" ]; then
  local_ip=$(ipconfig getifaddr en1 2>/dev/null)
fi

echo
echo "正在启动人才九宫格服务..."
echo
echo "本机访问地址："
echo "  http://127.0.0.1:${PORT}/index.html"
echo
if [ -n "${local_ip}" ]; then
  echo "同一局域网其他电脑访问："
  echo "  http://${local_ip}:${PORT}/index.html"
else
  echo "未自动识别到局域网 IP。可在 系统设置 > Wi-Fi > 详细信息 中查看本机 IP。"
fi
echo

URL="http://127.0.0.1:${PORT}/index.html"
LOG_FILE="server.log"
echo > "${LOG_FILE}"
python3 server.py --host "${HOST}" --port "${PORT}" > "${LOG_FILE}" 2>&1 &
SERVER_PID=$!

for _ in {1..30}; do
  if curl -fsS "${URL}" >/dev/null 2>&1; then
    open "${URL}"
    echo "服务已启动，请保持此窗口不要关闭。"
    wait "${SERVER_PID}"
    echo
    echo "服务已停止。"
    read -n 1 -s -r -p "按任意键退出"
    exit 0
  fi
  if ! kill -0 "${SERVER_PID}" >/dev/null 2>&1; then
    break
  fi
  sleep 1
done

echo
echo "服务没有正常启动，错误信息如下："
cat "${LOG_FILE}"
echo
read -n 1 -s -r -p "按任意键退出"
