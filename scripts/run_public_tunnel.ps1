param(
    [int]$Port = 8770,
    [string]$Cloudflared = "$env:TEMP\cloudflared.exe",
    [string]$LinkFile = ""
)

$ErrorActionPreference = "Continue"
$targetUrl = "http://127.0.0.1:$Port"

function Save-LinkFile {
    param([string]$Url)
    if (-not $LinkFile) { return }
    $dir = Split-Path -Parent $LinkFile
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $full = if ($Url -match "/index\.html$") { $Url } else { "$Url/index.html" }
    $lines = @(
        "Talent Review Public URL"
        "========================"
        "Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        ""
        "Share: $full"
        ""
        "Note: link expires when this tunnel window is closed."
    )
    Set-Content -Path $LinkFile -Value ($lines -join [Environment]::NewLine) -Encoding UTF8
    Write-Host ""
    Write-Host "Saved: $LinkFile"
    Write-Host "URL: $full"
    Write-Host ""
}

if (-not (Test-Path $Cloudflared)) {
    Write-Host "Downloading cloudflared..."
    Invoke-WebRequest -Uri "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe" -OutFile $Cloudflared -UseBasicParsing
}

$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $Cloudflared
$psi.Arguments = "tunnel --url $targetUrl"
$psi.UseShellExecute = $false
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.CreateNoWindow = $true

$process = New-Object System.Diagnostics.Process
$process.StartInfo = $psi
$null = $process.Start()

while (-not $process.HasExited) {
    foreach ($reader in @($process.StandardError, $process.StandardOutput)) {
        while (-not $reader.EndOfStream) {
            $line = $reader.ReadLine()
            if (-not $line) { break }
            Write-Host $line
            if ($line -match '(https://[a-z0-9-]+\.trycloudflare\.com)') {
                Save-LinkFile -Url $Matches[1]
            }
        }
    }
    Start-Sleep -Milliseconds 200
}

$process.WaitForExit()
