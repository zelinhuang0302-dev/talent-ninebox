@echo off
setlocal
set "PORT=%~1"
set "TRIES=%~2"
if "%TRIES%"=="" set "TRIES=30"
set /a N=0

:loop
set /a N+=1
powershell -NoProfile -Command "try { $r = Invoke-WebRequest -Uri 'http://127.0.0.1:%PORT%/api/server/status' -TimeoutSec 2 -UseBasicParsing; if ($r.StatusCode -eq 200) { exit 0 } else { exit 1 } } catch { exit 1 }" >nul 2>nul
if not errorlevel 1 exit /b 0
if %N% geq %TRIES% exit /b 1
timeout /t 1 /nobreak >nul
goto loop
