@echo off
setlocal
set "PORT=%~1"
set "TRIES=%~2"
if "%PORT%"=="" set "PORT=8770"
if "%TRIES%"=="" set "TRIES=90"
set /a N=0

:loop
set /a N+=1

rem curl (Win10+) - no PowerShell needed
where curl >nul 2>nul
if not errorlevel 1 (
  curl -sf "http://127.0.0.1:%PORT%/api/server/status" >nul 2>nul
  if not errorlevel 1 exit /b 0
  goto wait
)

rem fallback: PowerShell if available
powershell -NoProfile -Command "try{(Invoke-WebRequest -Uri 'http://127.0.0.1:%PORT%/api/server/status' -TimeoutSec 2 -UseBasicParsing).StatusCode}catch{exit 1}" >nul 2>nul
if not errorlevel 1 exit /b 0

:wait
if %N% geq %TRIES% exit /b 1
if %N%==1 echo     waiting for port %PORT% ...
if %N%==15 echo     still starting (first run may take 1-2 min) ...
if %N%==45 echo     please wait, do not close this window ...
timeout /t 1 /nobreak >nul
goto loop
