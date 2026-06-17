@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

set "PORT=8770"
set "HOST=0.0.0.0"
cd /d "%~dp0"
title 人才九宫格 - 端口 %PORT%

echo.
echo ========================================
echo   三七互娱集团人才盘点
echo ========================================
echo.

if not exist "server.py" (
  echo [错误] 找不到 server.py
  echo.
  echo 请勿从 zip 压缩包内直接运行。
  echo 请右键 zip，选择「全部解压」，再双击解压后文件夹里的本文件。
  echo.
  pause
  exit /b 1
)

if not exist "index.html" (
  echo [错误] 找不到 index.html，请重新解压完整安装包。
  pause
  exit /b 1
)

call "%~dp0scripts\find_python.bat"
if not defined PY (
  echo [错误] 未检测到 Python 3
  echo.
  echo 1. 打开 https://www.python.org/downloads/ 安装 Python 3
  echo 2. 安装时勾选 "Add python.exe to PATH"
  echo 3. 安装完成后重新双击本文件
  echo.
  echo 也可先双击「环境检测.bat」查看详细说明
  pause
  exit /b 1
)

echo 使用 Python：%PY%
%PY% --version
echo.

echo 正在检查依赖（首次运行会自动安装）...
%PY% -c "import openpyxl, docx, pptx" >nul 2>nul
if errorlevel 1 (
  echo 正在安装依赖包，请稍候...
  %PY% -m pip install -r requirements.txt
  if errorlevel 1 (
    echo.
    echo [错误] 依赖安装失败。请检查网络，或运行「环境检测.bat」
    pause
    exit /b 1
  )
)

echo 正在释放端口 %PORT% ...
for /f "tokens=5" %%a in ('netstat -ano 2^>nul ^| findstr ":%PORT%" ^| findstr "LISTENING"') do (
  taskkill /F /PID %%a >nul 2>nul
)

echo.
echo 本机访问：http://127.0.0.1:%PORT%/index.html
echo 局域网访问：http://你的IPv4地址:%PORT%/index.html
echo.
echo 提示：请保持本窗口打开；关闭后服务停止。
echo 异常退出会在 10 秒后自动重启。
echo.
ipconfig 2>nul | findstr /R /C:"IPv4"
echo.

set "BROWSER_OPENED="

:serve_loop
echo [%date% %time%] 正在启动服务...
start "TalentNineBoxServer" /MIN cmd /c "%PY% server.py --host %HOST% --port %PORT%"
call "%~dp0scripts\wait_for_port.bat" %PORT% 30
if errorlevel 1 (
  echo.
  echo [错误] 服务启动失败。请双击「环境检测.bat」排查。
  echo 10 秒后重试...
  timeout /t 10 /nobreak >nul
  goto serve_loop
)

if not defined BROWSER_OPENED (
  set "BROWSER_OPENED=1"
  echo 正在打开浏览器...
  start "" "http://127.0.0.1:%PORT%/index.html"
)

echo 服务已运行（后台窗口：TalentNineBoxServer）
echo 按 Ctrl+C 可停止本脚本；或直接关闭本窗口。

:wait_exit
timeout /t 5 /nobreak >nul
tasklist /FI "WINDOWTITLE eq TalentNineBoxServer" 2>nul | find /I "cmd.exe" >nul
if not errorlevel 1 goto wait_exit

echo.
echo [%date% %time%] 服务已停止，10 秒后自动重启...
timeout /t 10 /nobreak >nul
goto serve_loop
