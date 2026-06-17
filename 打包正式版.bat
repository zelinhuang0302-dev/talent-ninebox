@echo off
chcp 65001 >nul
cd /d "%~dp0"
call "%~dp0scripts\find_python.bat"
if not defined PY (
  echo [错误] 打包机需要 Python 3（仅管理员打包时用，业务同事不需要装 Python）
  pause
  exit /b 1
)
echo 正在生成免安装 Python 正式版 zip，请稍候...
"%PY%" "%~dp0scripts\pack_windows_portable.py"
if errorlevel 1 (
  echo [错误] 打包失败
  pause
  exit /b 1
)
echo.
echo 已生成：
echo   %~dp0三七互娱人才盘点-正式版.zip
echo   %~dp0release\业务使用包\三七互娱人才盘点-正式版.zip
echo.
pause
