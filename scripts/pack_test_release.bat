@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0.."
set "STAGE=%TEMP%\talent-review-test"
set "ZIP=release\三七互娱人才盘点-测试版.zip"

if exist "%STAGE%" rmdir /s /q "%STAGE%"
mkdir "%STAGE%"
mkdir "%STAGE%\scripts"
mkdir "%STAGE%\assets"
mkdir "%STAGE%\data\demo"
mkdir "%STAGE%\data\报告生成\templates"

copy /Y "启动人才九宫格.bat" "%STAGE%\" >nul
copy /Y "环境检测.bat" "%STAGE%\" >nul
copy /Y "请先读我.txt" "%STAGE%\" >nul
copy /Y "复制给AI的启动指令.txt" "%STAGE%\" >nul
copy /Y "发给测试同事-使用说明.md" "%STAGE%\" >nul
copy /Y "index.html" "%STAGE%\" >nul
copy /Y "server.py" "%STAGE%\" >nul
copy /Y "report_engine.py" "%STAGE%\" >nul
copy /Y "requirements.txt" "%STAGE%\" >nul
copy /Y "README_使用说明.md" "%STAGE%\" >nul
copy /Y "测试分发说明.md" "%STAGE%\" >nul
copy /Y "scripts\find_python.bat" "%STAGE%\scripts\" >nul
copy /Y "scripts\wait_for_port.bat" "%STAGE%\scripts\" >nul
xcopy /E /I /Y "assets" "%STAGE%\assets" >nul
xcopy /E /I /Y "data\demo" "%STAGE%\data\demo" >nul
xcopy /E /I /Y "data\报告生成\templates" "%STAGE%\data\报告生成\templates" >nul
if exist "data\盘点结果导入模板.xlsx" copy /Y "data\盘点结果导入模板.xlsx" "%STAGE%\data\" >nul
copy /Y "data\demo\talent_review_demo_50.json" "%STAGE%\data\talent_review_2026.json" >nul

if not exist "release" mkdir "release"
if exist "%ZIP%" del /f /q "%ZIP%"

powershell -NoProfile -Command "Compress-Archive -Path (Join-Path $env:TEMP 'talent-review-test\*') -DestinationPath (Join-Path (Get-Location) 'release\三七互娱人才盘点-测试版.zip') -Force"

rmdir /s /q "%STAGE%"

echo.
echo Packed: %ZIP%
dir "%ZIP%"
echo.