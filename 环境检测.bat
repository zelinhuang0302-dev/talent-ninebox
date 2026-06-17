@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 人才九宫格 - 环境检测

echo.
echo ========================================
echo   人才九宫格 - 环境检测
echo ========================================
echo.
echo 当前目录：%CD%
echo.

if not exist "server.py" (
  echo [失败] 找不到 server.py
  echo.
  echo 常见原因：没有解压 zip，或从压缩包里直接双击 bat。
  echo 请右键 zip -^> 全部解压，再双击解压文件夹里的 bat。
  goto end
)
echo [通过] server.py 存在

if not exist "index.html" (
  echo [失败] 找不到 index.html
  goto end
)
echo [通过] index.html 存在

call "%~dp0scripts\find_python.bat"
if not defined PY (
  echo [失败] 未检测到 Python 3.8+
  echo.
  echo 请安装 Python 3：https://www.python.org/downloads/
  echo 安装时务必勾选 "Add python.exe to PATH"
  echo 安装完成后关闭本窗口，重新双击「启动人才九宫格.bat」
  goto end
)
echo [通过] Python：%PY%
%PY% --version

echo.
echo 正在检查依赖包...
%PY% -c "import openpyxl, docx, pptx" >nul 2>nul
if errorlevel 1 (
  echo [提示] 缺少依赖，正在自动安装（首次约 1-2 分钟）...
  %PY% -m pip install -r requirements.txt
  if errorlevel 1 (
    echo [失败] 依赖安装失败，请检查网络或联系管理员
    goto end
  )
)
echo [通过] 依赖包已就绪

echo.
echo 正在测试启动服务（5 秒）...
start "TalentTest" /MIN cmd /c "%PY% server.py --host 127.0.0.1 --port 8770"
call "%~dp0scripts\wait_for_port.bat" 8770 20
if errorlevel 1 (
  echo [失败] 服务无法在 8770 端口启动
  echo 可能端口被占用，请关闭其他人才九宫格窗口后重试
  taskkill /F /FI "WINDOWTITLE eq TalentTest*" >nul 2>nul
  goto end
)
echo [通过] 服务可正常启动
echo.
echo 测试地址：http://127.0.0.1:8770/index.html
start "" "http://127.0.0.1:8770/index.html"
echo.
echo 环境检测通过。请关闭测试窗口后，使用「启动人才九宫格.bat」正式使用。
echo （测试服务窗口标题为 TalentTest，可在任务栏关闭）

:end
echo.
pause
