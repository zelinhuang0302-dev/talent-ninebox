@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 取消开机自启

echo 将移除 TalentNineBox-Server / TalentNineBox-Tunnel 计划任务
pause

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install_autostart.ps1" -Uninstall
pause
