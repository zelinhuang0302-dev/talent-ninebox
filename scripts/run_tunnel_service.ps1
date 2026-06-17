param(
    [int]$Port = 8770,
    [string]$Cloudflared = "$env:TEMP\cloudflared.exe",
    [string]$LinkFile = ""
)

$ErrorActionPreference = "Continue"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot = Split-Path -Parent $scriptDir
if (-not $LinkFile) {
    $LinkFile = Join-Path $projectRoot "release\公网链接-当前.txt"
}

function Test-LocalServer {
    try {
        $r = Invoke-WebRequest -Uri "http://127.0.0.1:$Port/api/server/status" -TimeoutSec 3 -UseBasicParsing
        return $r.StatusCode -eq 200
    } catch {
        return $false
    }
}

if (-not (Test-Path $Cloudflared)) {
    Write-Host "[tunnel] Downloading cloudflared..."
    Invoke-WebRequest -Uri "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe" -OutFile $Cloudflared -UseBasicParsing
}

Write-Host "[tunnel] Background tunnel service started. Link file: $LinkFile"
Write-Host "[tunnel] Note: quick tunnel URL may change after each restart."

while ($true) {
    if (-not (Test-LocalServer)) {
        Write-Host "[tunnel] Waiting for local server on port $Port..."
        Start-Sleep -Seconds 15
        continue
    }

    Write-Host "[tunnel] Starting cloudflared quick tunnel..."
    try {
        & (Join-Path $scriptDir "run_public_tunnel.ps1") -Port $Port -Cloudflared $Cloudflared -LinkFile $LinkFile
    } catch {
        Write-Host "[tunnel] Error: $_"
    }

    Write-Host "[tunnel] Tunnel ended. Restarting in 15 seconds..."
    Start-Sleep -Seconds 15
}
