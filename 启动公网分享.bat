@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title 人才九宫格 - 公网分享隧道

set "PORT=8770"
set "CF=%TEMP%\cloudflared.exe"
set "LINK_FILE=%~dp0release\公网链接-当前.txt"

where python >nul 2>nul
if errorlevel 1 (
  echo 未检测到 Python，请先安装 Python 3。
  pause
  exit /b 1
)

netstat -ano | findstr ":%PORT%" | findstr "LISTENING" >nul
if errorlevel 1 (
  echo 本地服务未运行，正在启动...
  start "人才九宫格服务" /MIN cmd /c "cd /d %~dp0 && python server.py --host 0.0.0.0 --port %PORT%"
  timeout /t 3 /nobreak >nul
)

if not exist "%CF%" (
  echo 正在下载 cloudflared 隧道工具（仅首次需要）...
  powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe' -OutFile '%CF%' -UseBasicParsing"
)

echo.
echo ========================================
echo  公网分享（发给同事，无需同一 WiFi）
echo ========================================
echo.
echo 重要：每次运行都会生成【新链接】，旧链接会失效。
echo 请保持本窗口不要关闭；关闭后公网链接立即失效。
echo.
echo 正在建立隧道，请等待下方出现 trycloudflare.com 链接...
echo 新链接会自动写入：release\公网链接-当前.txt
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\run_public_tunnel.ps1" -Port %PORT% -Cloudflared "%CF%" -LinkFile "%LINK_FILE%"

echo.
echo 隧道已结束，公网链接已失效。
pause
