"""Build Windows portable zip: onedir exe, no Python, max compatibility."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
STAGE = Path(__import__("tempfile").gettempdir()) / "talent-review-portable"
OUTDIR = ROOT / "release" / "业务使用包"
ZIP_NAMES = ["TalentReview.zip", "三七互娱人才盘点-正式版.zip"]
EXE_FOLDER = "server"
EXE_NAME = "talent-ninebox-server.exe"

EMPTY_JSON = {
    "data/talent_review_2026.json": [],
    "data/people_profiles.json": [],
    "data/employee_manager_map.json": {
        "sourceFile": "",
        "generatedAt": "",
        "byEmployeeId": {},
        "byName": {},
    },
    "data/calibration_baseline.json": {
        "version": "2026-talent-calibration-baseline-v1",
        "createdAt": "",
        "updatedAt": "",
        "byEmployeeId": {},
        "byName": {},
    },
    "data/calibration_overrides.json": {
        "version": "2026-talent-calibration-v1",
        "updatedAt": "",
        "changes": [],
    },
    "data/calibration_history.json": {
        "version": "2026-talent-calibration-history-v1",
        "updatedAt": "",
        "events": [],
    },
    "data/talent_pools.json": {"pools": []},
    "data/cadre_360_ratings.json": {
        "updatedAt": "",
        "rows": 0,
        "byEmployeeId": {},
        "byName": {},
    },
    "data/报告生成/generated_report.json": {
        "content": "",
        "updatedAt": "",
        "source": "none",
    },
}

EMPTY_DIRS = [
    "data/盘点结果",
    "data/25年度绩效",
    "data/员工关系",
    "data/干部360评分",
    "data/无成长表",
    "data/人才池",
    "data/uploads",
    "data/exports",
    "data/demo",
    "logs",
]

START_BAT = r"""@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"
set "PORT=8770"
title TalentReview

echo.
echo ========================================
echo   Talent Review - Starting
echo ========================================
echo.

if not exist "%~dp0server\talent-ninebox-server.exe" (
  echo [ERROR] server\talent-ninebox-server.exe not found.
  echo Extract the FULL zip to a folder e.g. C:\TalentReview
  echo Do NOT run from inside the zip file.
  pause
  exit /b 1
)

if not exist "logs" mkdir "logs"

echo [step 1] Unblock files (Windows may block downloaded exe)...
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%~dp0' -Recurse -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue" >nul 2>nul

echo [step 2] Free port %PORT% ...
for /f "tokens=5" %%a in ('netstat -ano 2^>nul ^| findstr ":%PORT%" ^| findstr "LISTENING"') do (
  taskkill /F /PID %%a >nul 2>nul
)

echo [step 3] Start server (first run: wait 1-2 minutes)...
start "TalentReviewServer" /MIN "%~dp0server\run_server.bat" %PORT%

call "%~dp0scripts\wait_for_port.bat" %PORT% 120
if errorlevel 1 (
  echo.
  echo [WARN] Server slow or blocked. Trying to open browser anyway...
  echo If page is blank: wait 30 sec and refresh, or run Diagnose.bat
  echo See logs\server.log
  echo.
) else (
  echo [step 4] Server OK.
)

start "" "http://127.0.0.1:%PORT%/index.html?v=20260617b"
echo.
echo ========================================
echo   Open in browser:
echo   http://127.0.0.1:%PORT%/index.html?v=20260617b
echo ========================================
echo.
echo Keep THIS window open. Closing stops the app.
echo If failed: double-click Diagnose.bat and send logs\server.log to IT.
echo.
pause
"""

DIAGNOSE_BAT = r"""@echo off
cd /d "%~dp0"
set "PORT=8770"
echo Running server in this window (errors will show here)...
echo Press Ctrl+C to stop.
echo.
if not exist "server\talent-ninebox-server.exe" (
  echo ERROR: server\talent-ninebox-server.exe missing
  pause
  exit /b 1
)
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%~dp0' -Recurse -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue" >nul 2>nul
cd /d "%~dp0server"
talent-ninebox-server.exe --host 127.0.0.1 --port %PORT%
pause
"""

RUN_SERVER_BAT = r"""@echo off
cd /d "%~dp0"
set "PORT=%~1"
if "%PORT%"=="" set "PORT=8770"
if not exist "..\logs" mkdir "..\logs"
talent-ninebox-server.exe --host 127.0.0.1 --port %PORT% >> "..\logs\server.log" 2>&1
"""

README = """Talent Review / 人才九宫格 正式版
================================

[IMPORTANT] Extract zip FIRST. Do not double-click inside the zip.

Steps:
1. Right-click zip -> Extract All -> e.g. C:\\TalentReview
2. Double-click Start.bat
3. Wait until you see the URL, browser opens automatically
   http://127.0.0.1:8770/index.html

If Start.bat fails:
- Run Diagnose.bat and read error messages in the window
- Send logs\\server.log to admin
- Right-click zip -> Properties -> Unblock (if shown), extract again

Do NOT open index.html directly (will be blank).

No Python required. Data stays on your PC only.
"""


def _write_bat(path: Path, content: str) -> None:
    try:
        path.write_text(content, encoding="gbk")
    except UnicodeEncodeError:
        path.write_text(content, encoding="utf-8")


def build_onedir_exe() -> Path:
    dist_dir = ROOT / "dist" / "talent-ninebox-server"
    # Always rebuild when packaging (server.py may have changed)
    if dist_dir.exists():
        shutil.rmtree(dist_dir)
    build_dir = ROOT / "build_portable"
    if build_dir.exists():
        shutil.rmtree(build_dir)

    subprocess.run([sys.executable, "-m", "pip", "install", "pyinstaller", "-q"], check=True, cwd=ROOT)
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--clean",
        "--noconfirm",
        "--onedir",
        "--name",
        "talent-ninebox-server",
        "--hidden-import",
        "report_engine",
        "--hidden-import",
        "openpyxl",
        "--hidden-import",
        "docx",
        "--hidden-import",
        "pptx",
        "--collect-submodules",
        "openpyxl",
        str(ROOT / "server.py"),
    ]
    subprocess.run(cmd, check=True, cwd=ROOT)
    exe = dist_dir / EXE_NAME
    if not exe.exists():
        raise FileNotFoundError(f"Missing {exe}")
    return dist_dir


def write_empty_data(stage: Path) -> None:
    for rel in EMPTY_DIRS:
        (stage / rel).mkdir(parents=True, exist_ok=True)
    for rel, payload in EMPTY_JSON.items():
        path = stage / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (stage / "data/demo/README.txt").write_text(
        "No demo data. Upload your Excel in Import page.\n",
        encoding="utf-8",
    )
    template = ROOT / "data/盘点结果导入模板.xlsx"
    if template.exists():
        shutil.copy2(template, stage / "data/盘点结果导入模板.xlsx")


def main() -> int:
    print("Building onedir server (more compatible than single exe)...")
    server_dir = build_onedir_exe()

    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir(parents=True)

    shutil.copytree(server_dir, STAGE / EXE_FOLDER)
    _write_bat(STAGE / EXE_FOLDER / "run_server.bat", RUN_SERVER_BAT)
    shutil.copy2(ROOT / "index.html", STAGE / "index.html")
    shutil.copytree(ROOT / "assets", STAGE / "assets")
    shutil.copytree(ROOT / "data/报告生成/templates", STAGE / "data/报告生成/templates")
    (STAGE / "scripts").mkdir(parents=True, exist_ok=True)
    shutil.copy2(ROOT / "scripts/wait_for_port.bat", STAGE / "scripts/wait_for_port.bat")
    write_empty_data(STAGE)
    _write_bat(STAGE / "Start.bat", START_BAT)
    _write_bat(STAGE / "Diagnose.bat", DIAGNOSE_BAT)
    (STAGE / "README.txt").write_text(README, encoding="utf-8")

    OUTDIR.mkdir(parents=True, exist_ok=True)
    targets = [OUTDIR / name for name in ZIP_NAMES] + [ROOT / name for name in ZIP_NAMES]
    for target in targets:
        if target.exists():
            target.unlink()
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
            for path in STAGE.rglob("*"):
                if path.is_file():
                    zf.write(path, path.relative_to(STAGE).as_posix())

    shutil.rmtree(STAGE)
    primary = ROOT / "TalentReview.zip"
    size_mb = primary.stat().st_size / (1024 * 1024)
    print(f"Packed: {primary}")
    print(f"Size:   {size_mb:.1f} MB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
