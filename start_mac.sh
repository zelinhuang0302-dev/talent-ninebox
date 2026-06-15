#!/bin/bash
cd "$(dirname "$0")" || exit 1
PORT=8770
while lsof -ti tcp:"${PORT}" >/dev/null 2>&1; do
  PORT=$((PORT + 1))
done
URL="http://127.0.0.1:${PORT}/index.html"
LOG_FILE="server.log"
echo "本机访问地址：${URL}"
echo > "${LOG_FILE}"
python3 server.py --host 127.0.0.1 --port "${PORT}" > "${LOG_FILE}" 2>&1 &
SERVER_PID=$!
for _ in {1..30}; do
  if curl -fsS "${URL}" >/dev/null 2>&1; then
    open "${URL}"
    wait "${SERVER_PID}"
    exit $?
  fi
  if ! kill -0 "${SERVER_PID}" >/dev/null 2>&1; then
    break
  fi
  sleep 1
done
echo "服务没有正常启动，请查看 ${LOG_FILE}："
cat "${LOG_FILE}"
exit 1
