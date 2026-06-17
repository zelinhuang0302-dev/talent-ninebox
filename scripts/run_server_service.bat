@echo off
chcp 65001 >nul
setlocal
set "PORT=8770"
set "HOST=0.0.0.0"
cd /d "%~dp0.."

where python >nul 2>nul
if errorlevel 1 exit /b 1

:serve_loop
python server.py --host %HOST% --port %PORT%
timeout /t 10 /nobreak >nul
goto serve_loop
