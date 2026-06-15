#!/bin/bash
set -e

cd "$(dirname "$0")"

APP_NAME="人才九宫格"
SERVER_NAME="talent-ninebox-server"
PORT="8770"
BUILD_DIR="build_mac"
RELEASE_DIR="release_mac"
PACKAGE_DIR="${RELEASE_DIR}/${APP_NAME}-mac"

echo "正在检查 Python 3..."
if ! command -v python3 >/dev/null 2>&1; then
  echo "未检测到 python3。打包机需要安装 Python 3。"
  echo "下载地址：https://www.python.org/downloads/macos/"
  read -n 1 -s -r -p "按任意键退出"
  exit 1
fi

echo "正在准备打包环境..."
rm -rf "${BUILD_DIR}" "${RELEASE_DIR}" dist
python3 -m venv "${BUILD_DIR}/venv"
source "${BUILD_DIR}/venv/bin/activate"
python -m pip install --upgrade pip
python -m pip install pyinstaller

echo "正在生成 Mac 免 Python 后端..."
pyinstaller --clean --onefile --name "${SERVER_NAME}" server.py

echo "正在整理发布目录..."
mkdir -p "${PACKAGE_DIR}"
cp "dist/${SERVER_NAME}" "${PACKAGE_DIR}/${SERVER_NAME}"
cp index.html "${PACKAGE_DIR}/index.html"
cp README_使用说明.md "${PACKAGE_DIR}/README_使用说明.md"
cp -R data "${PACKAGE_DIR}/data"
rm -rf "${PACKAGE_DIR}/data/backups"
find "${PACKAGE_DIR}" -name "__pycache__" -type d -prune -exec rm -rf {} +
find "${PACKAGE_DIR}" -name "*.pyc" -delete
find "${PACKAGE_DIR}" -name "*.log" -delete

cat > "${PACKAGE_DIR}/启动人才九宫格.command" <<EOF
#!/bin/bash
cd "\$(dirname "\$0")" || exit 1
PORT=${PORT}
echo "正在清理旧服务端口 8765 / \${PORT} ..."
for old_port in 8765 "\${PORT}"; do
  old_pids=\$(lsof -ti tcp:"\${old_port}" 2>/dev/null)
  if [ -n "\${old_pids}" ]; then
    kill -9 \${old_pids} 2>/dev/null
  fi
done
local_ip=\$(ipconfig getifaddr en0 2>/dev/null)
if [ -z "\${local_ip}" ]; then
  local_ip=\$(ipconfig getifaddr en1 2>/dev/null)
fi
echo
echo "本机访问地址："
echo "  http://127.0.0.1:\${PORT}/index.html"
if [ -n "\${local_ip}" ]; then
  echo
  echo "同一局域网其他电脑访问："
  echo "  http://\${local_ip}:\${PORT}/index.html"
fi
echo
open "http://127.0.0.1:\${PORT}/index.html"
./${SERVER_NAME} --host 0.0.0.0 --port "\${PORT}"
echo
echo "服务已停止。"
read -n 1 -s -r -p "按任意键退出"
EOF

chmod +x "${PACKAGE_DIR}/${SERVER_NAME}" "${PACKAGE_DIR}/启动人才九宫格.command"

echo "正在压缩发布包..."
cd "${RELEASE_DIR}"
zip -qry "${APP_NAME}-mac.zip" "${APP_NAME}-mac"
cd ..

echo
echo "Mac 免 Python 版本已生成："
echo "  ${RELEASE_DIR}/${APP_NAME}-mac.zip"
echo
echo "把这个 zip 发给 Mac 同事即可。对方解压后双击 启动人才九宫格.command。"
read -n 1 -s -r -p "按任意键退出"
