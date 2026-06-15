@echo off
chcp 65001 >nul
cd /d "%~dp0\.."
title 初始化 Git 仓库

call scripts\setup_git.bat
