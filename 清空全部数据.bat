@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 清空全部人员数据

echo.
echo ========================================
echo   清空全部导入数据与校准记录
echo ========================================
echo.
echo 将删除：盘点表、绩效、360、无成长表、校准、导出缓存等
echo 不会删除：程序代码、导入模板、报告模板
echo.
set /p CONFIRM=确认清空？输入 YES 继续：
if /I not "%CONFIRM%"=="YES" (
  echo 已取消。
  pause
  exit /b 0
)

call "%~dp0scripts\find_python.bat"
if not defined PY (
  echo [错误] 未检测到 Python 3
  pause
  exit /b 1
)

"%PY%" "%~dp0scripts\clear_local_data.py"
if errorlevel 1 (
  echo [错误] 清空失败
  pause
  exit /b 1
)

echo.
echo 完成。请重新打开浏览器页面，人员数应为 0。
echo.
pause
