param(
    [string]$ProjectRoot = (Split-Path -Parent $PSScriptRoot)
)

$ErrorActionPreference = "Stop"
$stagingName = "三七互娱人才盘点-正式版"
$stagingDir = Join-Path $env:TEMP $stagingName
$releaseDir = Join-Path $ProjectRoot "release"
$businessDir = Join-Path $releaseDir "业务使用包"
$outputZip = Join-Path $businessDir "$stagingName.zip"

$includeFiles = @(
    "启动人才九宫格.bat",
    "启动公网分享.bat",
    "环境检测.bat",
    "请先读我-正式版.txt",
    "index.html",
    "server.py",
    "report_engine.py",
    "requirements.txt",
    "README_使用说明.md"
)

$includeDirs = @(
    "assets",
    "data\报告生成\templates",
    "scripts",
    "发给AI-使用包"
)

$emptyJson = @{
    "data\talent_review_2026.json" = "[]"
    "data\people_profiles.json" = "[]"
    "data\employee_manager_map.json" = '{"sourceFile":"","generatedAt":"","byEmployeeId":{},"byName":{}}'
    "data\calibration_baseline.json" = '{"version":"2026-talent-calibration-baseline-v1","createdAt":"","updatedAt":"","byEmployeeId":{},"byName":{}}'
    "data\calibration_overrides.json" = '{"version":"2026-talent-calibration-v1","updatedAt":"","changes":[]}'
    "data\calibration_history.json" = '{"version":"2026-talent-calibration-history-v1","updatedAt":"","events":[]}'
    "data\talent_pools.json" = '{"pools":[]}'
    "data\cadre_360_ratings.json" = '{"updatedAt":"","rows":0,"byEmployeeId":{},"byName":{}}'
    "data\报告生成\generated_report.json" = '{"content":"","updatedAt":"","source":"none"}'
}

if (Test-Path $stagingDir) { Remove-Item $stagingDir -Recurse -Force }
New-Item -ItemType Directory -Path $stagingDir -Force | Out-Null

foreach ($item in $includeFiles) {
    $src = Join-Path $ProjectRoot $item
    if (-not (Test-Path $src)) {
        if ($item -eq "请先读我-正式版.txt") {
            Copy-Item (Join-Path $ProjectRoot "请先读我.txt") (Join-Path $stagingDir "请先读我.txt") -Force
            continue
        }
        Write-Warning "Skip missing: $item"
        continue
    }
    $destName = if ($item -eq "请先读我-正式版.txt") { "请先读我.txt" } else { Split-Path -Leaf $item }
    Copy-Item $src (Join-Path $stagingDir $destName) -Force
}

foreach ($item in $includeDirs) {
    $src = Join-Path $ProjectRoot $item
    if (-not (Test-Path $src)) {
        Write-Warning "Skip missing dir: $item"
        continue
    }
    $dest = Join-Path $stagingDir $item
    $destParent = Split-Path -Parent $dest
    if (-not (Test-Path $destParent)) { New-Item -ItemType Directory -Path $destParent -Force | Out-Null }
    Copy-Item $src $dest -Recurse -Force
}

# Only essential scripts (no admin/git/autostart)
$scriptKeep = @("find_python.bat", "wait_for_port.bat", "run_public_tunnel.ps1", "clear_local_data.py")
Get-ChildItem (Join-Path $stagingDir "scripts") -File | ForEach-Object {
    if ($scriptKeep -notcontains $_.Name) { Remove-Item $_.FullName -Force }
}

# Empty data dirs + template
$emptyDirs = @(
    "data\盘点结果", "data\25年度绩效", "data\员工关系", "data\干部360评分",
    "data\无成长表", "data\人才池", "data\uploads", "data\exports", "data\demo"
)
foreach ($dir in $emptyDirs) {
    New-Item -ItemType Directory -Path (Join-Path $stagingDir $dir) -Force | Out-Null
}
foreach ($pair in $emptyJson.GetEnumerator()) {
    $path = Join-Path $stagingDir $pair.Key
    $parent = Split-Path -Parent $path
    if (-not (Test-Path $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
    Set-Content -Path $path -Value $pair.Value -Encoding UTF8 -NoNewline
}
$template = Join-Path $ProjectRoot "data\盘点结果导入模板.xlsx"
if (Test-Path $template) {
    Copy-Item $template (Join-Path $stagingDir "data\盘点结果导入模板.xlsx") -Force
}
Set-Content -Path (Join-Path $stagingDir "data\demo\README.txt") -Encoding UTF8 -Value @"
正式版不包含演示人员数据。
首次使用请在「数据导入」页上传您自己的盘点 Excel。
"@

if (-not (Test-Path $businessDir)) { New-Item -ItemType Directory -Path $businessDir -Force | Out-Null }
if (Test-Path $outputZip) { Remove-Item $outputZip -Force }
Compress-Archive -Path (Join-Path $stagingDir "*") -DestinationPath $outputZip -Force
Remove-Item $stagingDir -Recurse -Force

# Copy AI prompt folder beside zip for easy forwarding
$aiSrc = Join-Path $ProjectRoot "发给AI-使用包"
$aiDest = Join-Path $businessDir "发给AI-使用包"
if (Test-Path $aiDest) { Remove-Item $aiDest -Recurse -Force }
Copy-Item $aiSrc $aiDest -Recurse -Force

Write-Host ""
Write-Host "Packed: $outputZip"
Write-Host "Size: $([math]::Round((Get-Item $outputZip).Length / 1MB, 2)) MB"
Write-Host "Business folder: $businessDir"
Write-Host ""
