@echo off
setlocal
cd /d "%~dp0"
title TalentNineBox

echo.
echo ========================================
echo   Talent Review - Starting...
echo ========================================
echo.

if not exist "server.py" (
  echo [ERROR] server.py not found. Extract the full zip first.
  pause
  exit /b 1
)

call "%~dp0scripts\find_python.bat"
if not defined PY (
  echo [ERROR] Python 3 not found.
  echo Use the zip version Start.bat - no Python needed.
  pause
  exit /b 1
)

set "PORT=8770"
echo [1/3] Starting server on port %PORT% ...
start "TalentNineBoxServer" /MIN cmd /c "%PY% server.py --host 127.0.0.1 --port %PORT%"
call "%~dp0scripts\wait_for_port.bat" %PORT% 30
if errorlevel 1 (
  echo [ERROR] Server failed to start.
  pause
  exit /b 1
)

echo [2/3] Opening browser ...
start "" "http://127.0.0.1:%PORT%/index.html?v=20260617d"
echo.
echo URL: http://127.0.0.1:%PORT%/index.html
echo Keep this window open.
echo.
pause
