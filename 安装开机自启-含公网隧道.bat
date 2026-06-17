@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 安装开机自启 - 本地服务 + 公网隧道

echo.
echo ========================================
echo  安装开机自启（本地服务 + 公网隧道）
echo ========================================
echo.
echo 将注册两个计划任务：
echo   1. TalentNineBox-Server   本地 8770
echo   2. TalentNineBox-Tunnel   Cloudflare 快速隧道
echo.
echo 重要：快速隧道链接仍可能在重启后变化！
echo 若要固定域名，请阅读 release\稳定公网链接说明.md
echo.
pause

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install_autostart.ps1" -Tunnel
if errorlevel 1 (
  echo 安装失败。
  pause
  exit /b 1
)

echo.
echo 是否立即启动？(Y/N)
choice /C YN /N /M "立即启动"
if errorlevel 2 goto end
schtasks /Run /TN TalentNineBox-Server >nul 2>&1
timeout /t 5 /nobreak >nul
schtasks /Run /TN TalentNineBox-Tunnel >nul 2>&1
echo 请稍候查看 release\公网链接-当前.txt 中的新链接

:end
echo.
pause
