@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title 推送到 GitHub

set "REPO=talent-ninebox"

where git >nul 2>nul
if errorlevel 1 (
  echo [错误] 未检测到 Git，请先安装 Git for Windows。
  pause
  exit /b 1
)

where gh >nul 2>nul
if errorlevel 1 (
  echo [错误] 未检测到 GitHub CLI。
  echo 请运行：winget install GitHub.cli
  echo 安装后重新双击本脚本。
  pause
  exit /b 1
)

echo === 步骤 1/2：登录 GitHub（浏览器授权，仅需一次）===
gh auth status >nul 2>nul
if errorlevel 1 (
  gh auth login -h github.com -p https -w
  if errorlevel 1 (
    echo 登录失败，请重试。
    pause
    exit /b 1
  )
)

echo.
echo === 步骤 2/2：创建仓库并推送 main ===
gh repo view %REPO% >nul 2>nul
if errorlevel 1 (
  gh repo create %REPO% --public --source=. --remote=origin --push --description "三七互娱人才九宫格盘点工具"
) else (
  git remote get-url origin >nul 2>nul
  if errorlevel 1 (
    for /f "delims=" %%i in ('gh api user -q .login') do set "GH_USER=%%i"
    git remote add origin https://github.com/%GH_USER%/%REPO%.git
  )
  git push -u origin main
)

if errorlevel 1 (
  echo.
  echo 推送失败。请检查 gh auth login 是否成功，或仓库名 %REPO% 是否可用。
  pause
  exit /b 1
)

echo.
echo 推送成功！
gh repo view --web 2>nul
pause
