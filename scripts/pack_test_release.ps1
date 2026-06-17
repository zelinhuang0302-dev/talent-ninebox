param(
    [string]$ProjectRoot = (Split-Path -Parent $PSScriptRoot),
    [string]$OutputZip = ""
)

$ErrorActionPreference = "Stop"
$stagingName = "三七互娱人才盘点-测试版"
$stagingDir = Join-Path $env:TEMP $stagingName
$releaseDir = Join-Path $ProjectRoot "release"

if (-not $OutputZip) {
    $OutputZip = Join-Path $releaseDir "$stagingName.zip"
}

$include = @(
    "启动人才九宫格.bat",
    "环境检测.bat",
    "请先读我.txt",
    "index.html",
    "server.py",
    "report_engine.py",
    "requirements.txt",
    "README_使用说明.md",
    "测试分发说明.md",
    "assets",
    "data\demo",
    "data\报告生成\templates",
    "data\盘点结果导入模板.xlsx",
    "data\数据库规则.md",
    "scripts\find_python.bat",
    "scripts\wait_for_port.bat"
)

if (Test-Path $stagingDir) { Remove-Item $stagingDir -Recurse -Force }
New-Item -ItemType Directory -Path $stagingDir -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $stagingDir "scripts") -Force | Out-Null

foreach ($item in $include) {
    $src = Join-Path $ProjectRoot $item
    if (-not (Test-Path $src)) {
        Write-Warning "Skip missing: $item"
        continue
    }
    $dest = Join-Path $stagingDir $item
    $destParent = Split-Path -Parent $dest
    if (-not (Test-Path $destParent)) { New-Item -ItemType Directory -Path $destParent -Force | Out-Null }
    if (Test-Path $src -PathType Container) {
        Copy-Item $src $dest -Recurse -Force
    } else {
        Copy-Item $src $dest -Force
    }
}

# Seed demo review data for first run
$demoJson = Join-Path $ProjectRoot "data\demo\talent_review_demo_50.json"
$targetReview = Join-Path $stagingDir "data\talent_review_2026.json"
if (Test-Path $demoJson) {
    Copy-Item $demoJson $targetReview -Force
}

if (-not (Test-Path $releaseDir)) { New-Item -ItemType Directory -Path $releaseDir -Force | Out-Null }
if (Test-Path $OutputZip) { Remove-Item $OutputZip -Force }
Compress-Archive -Path (Join-Path $stagingDir "*") -DestinationPath $OutputZip -Force
Remove-Item $stagingDir -Recurse -Force

Write-Host ""
Write-Host "Packed: $OutputZip"
Write-Host "Size: $([math]::Round((Get-Item $OutputZip).Length / 1MB, 2)) MB"
Write-Host ""
Write-Host "Send this zip to testers. They must EXTRACT before running bat."
