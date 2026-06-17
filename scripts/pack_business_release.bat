@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0.."
set "STAGE=%TEMP%\talent-review-prod"
set "OUTDIR=release\业务使用包"
set "ZIP=%OUTDIR%\三七互娱人才盘点-正式版.zip"

if exist "%STAGE%" rmdir /s /q "%STAGE%"
mkdir "%STAGE%"
mkdir "%STAGE%\scripts"
mkdir "%STAGE%\assets"
mkdir "%STAGE%\data\报告生成\templates"
mkdir "%STAGE%\data\盘点结果"
mkdir "%STAGE%\data\25年度绩效"
mkdir "%STAGE%\data\员工关系"
mkdir "%STAGE%\data\干部360评分"
mkdir "%STAGE%\data\无成长表"
mkdir "%STAGE%\data\人才池"
mkdir "%STAGE%\data\uploads"
mkdir "%STAGE%\data\exports"
mkdir "%STAGE%\data\demo"
mkdir "%STAGE%\发给AI-使用包"

copy /Y "启动人才九宫格.bat" "%STAGE%\" >nul
copy /Y "启动公网分享.bat" "%STAGE%\" >nul
copy /Y "环境检测.bat" "%STAGE%\" >nul
if exist "请先读我-正式版.txt" (copy /Y "请先读我-正式版.txt" "%STAGE%\请先读我.txt" >nul) else (copy /Y "请先读我.txt" "%STAGE%\" >nul)
copy /Y "index.html" "%STAGE%\" >nul
copy /Y "server.py" "%STAGE%\" >nul
copy /Y "report_engine.py" "%STAGE%\" >nul
copy /Y "requirements.txt" "%STAGE%\" >nul
if exist "README_使用说明.md" copy /Y "README_使用说明.md" "%STAGE%\" >nul
copy /Y "scripts\find_python.bat" "%STAGE%\scripts\" >nul
copy /Y "scripts\wait_for_port.bat" "%STAGE%\scripts\" >nul
copy /Y "scripts\run_public_tunnel.ps1" "%STAGE%\scripts\" >nul
xcopy /E /I /Y "assets" "%STAGE%\assets" >nul
xcopy /E /I /Y "data\报告生成\templates" "%STAGE%\data\报告生成\templates" >nul
xcopy /E /I /Y "发给AI-使用包" "%STAGE%\发给AI-使用包" >nul
if exist "data\盘点结果导入模板.xlsx" copy /Y "data\盘点结果导入模板.xlsx" "%STAGE%\data\" >nul

echo []>"%STAGE%\data\talent_review_2026.json"
echo []>"%STAGE%\data\people_profiles.json"
echo {"sourceFile":"","generatedAt":"","byEmployeeId":{},"byName":{}}>"%STAGE%\data\employee_manager_map.json"
echo {"version":"2026-talent-calibration-baseline-v1","createdAt":"","updatedAt":"","byEmployeeId":{},"byName":{}}>"%STAGE%\data\calibration_baseline.json"
echo {"version":"2026-talent-calibration-v1","updatedAt":"","changes":[]}>"%STAGE%\data\calibration_overrides.json"
echo {"version":"2026-talent-calibration-history-v1","updatedAt":"","events":[]}>"%STAGE%\data\calibration_history.json"
echo {"pools":[]}>"%STAGE%\data\talent_pools.json"
echo {"updatedAt":"","rows":0,"byEmployeeId":{},"byName":{}}>"%STAGE%\data\cadre_360_ratings.json"
echo {"content":"","updatedAt":"","source":"none"}>"%STAGE%\data\报告生成\generated_report.json"
echo 正式版不含演示数据，请在数据导入页上传您自己的 Excel.>"%STAGE%\data\demo\README.txt"

if not exist "%OUTDIR%" mkdir "%OUTDIR%"
if exist "%ZIP%" del /f /q "%ZIP%"

powershell -NoProfile -Command "Compress-Archive -Path (Join-Path $env:TEMP 'talent-review-prod\*') -DestinationPath (Join-Path (Get-Location) '%ZIP%') -Force"

xcopy /E /I /Y "发给AI-使用包" "%OUTDIR%\发给AI-使用包" >nul
copy /Y "release\业务使用包\README-先看这个.md" "%OUTDIR%\" >nul 2>nul

rmdir /s /q "%STAGE%"

echo.
echo Packed: %ZIP%
dir "%ZIP%"
echo AI folder: %OUTDIR%\发给AI-使用包
echo.
