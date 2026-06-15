@echo off
chcp 65001 >nul
setlocal

set "PORT=8770"
set "HOST=0.0.0.0"
cd /d "%~dp0"
title 人才九宫格复刻版 - 端口 %PORT%（原版8766不受影响）

where python >nul 2>nul
if errorlevel 1 (
  echo 未检测到 Python。请先安装 Python 3，然后重新双击本文件。
  echo 下载地址：https://www.python.org/downloads/
  pause
  exit /b 1
)

echo 正在清理旧服务端口 8765 / %PORT% ...
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":8765" ^| findstr "LISTENING"') do taskkill /F /PID %%a >nul 2>nul
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT%" ^| findstr "LISTENING"') do taskkill /F /PID %%a >nul 2>nul

echo.
echo 本机访问地址：
echo   http://127.0.0.1:%PORT%/index.html
echo.
echo 如果要让同一个局域网内的其他电脑访问：
echo   1. 保持这个窗口不要关闭
echo   2. 找到下面 IPv4 地址，例如 192.168.x.x 或 10.x.x.x
echo   3. 其他电脑浏览器打开：http://你的IPv4地址:%PORT%/index.html
echo.
echo 提示：服务异常退出后会在 10 秒内自动重启；彻底退出请直接关闭本窗口。
echo.
ipconfig | findstr /R /C:"IPv4"
echo.
start "" "http://127.0.0.1:%PORT%/index.html"

:serve_loop
echo [%date% %time%] 正在启动人才九宫格服务...
python server.py --host %HOST% --port %PORT%
set "EXIT_CODE=%ERRORLEVEL%"
echo.
echo [%date% %time%] 服务已停止（退出码 %EXIT_CODE%）。
echo 10 秒后自动重启；若要彻底退出，请现在关闭本窗口。
timeout /t 10
goto serve_loop
