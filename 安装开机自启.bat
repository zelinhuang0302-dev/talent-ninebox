@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 安装开机自启 - 人才九宫格本地服务

echo.
echo ========================================
echo  安装 Windows 开机自启（不依赖 Cursor）
echo ========================================
echo.
echo 将注册计划任务：TalentNineBox-Server
echo 登录 Windows 后自动启动本地服务（端口 8770）
echo.
echo 公网链接不会自动安装；需要公网请看：
echo   安装开机自启-含公网隧道.bat
echo   或 release\稳定公网链接说明.md
echo.
pause

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install_autostart.ps1"
if errorlevel 1 (
  echo.
  echo 安装失败，请以管理员身份重试或检查 Python 是否已安装。
  pause
  exit /b 1
)

echo.
echo 是否立即启动服务？(Y/N)
choice /C YN /N /M "立即启动"
if errorlevel 2 goto end
schtasks /Run /TN TalentNineBox-Server >nul 2>&1
timeout /t 3 /nobreak >nul
start "" "http://127.0.0.1:8770/index.html"

:end
echo.
pause
