@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0\.."

where git >nul 2>nul
if errorlevel 1 (
  echo [错误] 未检测到 Git。
  echo.
  echo 请先安装 Git for Windows：
  echo   https://git-scm.com/download/win
  echo.
  echo 安装时建议勾选「Add Git to PATH」，安装完成后重新双击本脚本。
  pause
  exit /b 1
)

if not exist ".git" (
  echo 正在初始化 Git 仓库...
  git init
  git branch -M main
) else (
  echo 已存在 .git 仓库，跳过 init。
)

echo.
echo 正在添加代码文件（业务数据已在 .gitignore 中排除）...
git add .gitignore .cursor/rules/git-workflow.mdc GIT使用说明.md
git add index.html server.py report_engine.py requirements.txt
git add README_使用说明.md 测试分发说明.md scripts/
git add data/demo/ "data/报告生成/templates/" data/ai_config.example.json
git add "data/数据库规则.md" "data/权限配置/README.md"
git add release/ *.bat *.command *.sh
if exist assets git add assets/

echo.
git status -sb
echo.

git diff --cached --quiet
if errorlevel 1 (
  set /p MSG=请输入提交说明（直接回车使用默认）: 
  if "%MSG%"=="" set "MSG=chore: 初始化 Git 仓库，纳入代码与模板"
  git commit -m "%MSG%"
  echo.
  echo [完成] 已创建提交。可用 git log --oneline 查看历史。
) else (
  echo [提示] 没有新的改动需要提交。
)

echo.
pause
