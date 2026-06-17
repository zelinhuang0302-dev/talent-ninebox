@echo off
set "PY="
set "PY_CMD="

where python >nul 2>nul
if not errorlevel 1 (
  python -c "import sys; raise SystemExit(0 if sys.version_info>=(3,8) else 1)" >nul 2>nul
  if not errorlevel 1 (
    set "PY=python"
    set "PY_CMD=python"
    goto :done
  )
)

where py >nul 2>nul
if not errorlevel 1 (
  py -3 -c "import sys; raise SystemExit(0 if sys.version_info>=(3,8) else 1)" >nul 2>nul
  if not errorlevel 1 (
    set "PY=py -3"
    set "PY_CMD=py -3"
    goto :done
  )
)

where python3 >nul 2>nul
if not errorlevel 1 (
  python3 -c "import sys; raise SystemExit(0 if sys.version_info>=(3,8) else 1)" >nul 2>nul
  if not errorlevel 1 (
    set "PY=python3"
    set "PY_CMD=python3"
    goto :done
  )
)

:done
exit /b 0
