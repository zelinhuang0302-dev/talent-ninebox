param(
    [switch]$Tunnel,
    [switch]$Uninstall,
    [switch]$Status
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$TaskServer = "TalentNineBox-Server"
$TaskTunnel = "TalentNineBox-Tunnel"
$ServerBat = Join-Path $ProjectRoot "scripts\run_server_service.bat"
$TunnelPs1 = Join-Path $ProjectRoot "scripts\run_tunnel_service.ps1"
$LogDir = Join-Path $ProjectRoot "release\logs"
$ServerLog = Join-Path $LogDir "server-service.log"
$TunnelLog = Join-Path $LogDir "tunnel-service.log"

function Write-TaskLog {
    param([string]$Path, [string]$Message)
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Add-Content -Path $Path -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Message" -Encoding UTF8
}

function Remove-ScheduledTaskSafe {
    param([string]$Name)
    $existing = Get-ScheduledTask -TaskName $Name -ErrorAction SilentlyContinue
    if ($existing) {
        Unregister-ScheduledTask -TaskName $Name -Confirm:$false
        Write-Host "Removed task: $Name"
    }
}

function New-ServerTask {
    $action = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c `"$ServerBat`" >> `"$ServerLog`" 2>&1" -WorkingDirectory $ProjectRoot
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1)
    Register-ScheduledTask -TaskName $TaskServer -Action $action -Trigger $trigger -Settings $settings -Description "Talent nine-box local server (port 8770)" -Force | Out-Null
    Write-Host "Installed: $TaskServer (runs at Windows logon)"
}

function New-TunnelTask {
    $psCmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$TunnelPs1`" >> `"$TunnelLog`" 2>&1"
    $action = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c $psCmd" -WorkingDirectory $ProjectRoot
    $trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
    $trigger.Delay = "PT1M"
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1)
    Register-ScheduledTask -TaskName $TaskTunnel -Action $action -Trigger $trigger -Settings $settings -Description "Talent nine-box Cloudflare quick tunnel" -Force | Out-Null
    Write-Host "Installed: $TaskTunnel (runs 1 min after logon)"
    Write-Host "Warning: quick tunnel URL still changes when tunnel restarts."
}

if ($Status) {
    foreach ($name in @($TaskServer, $TaskTunnel)) {
        $t = Get-ScheduledTask -TaskName $name -ErrorAction SilentlyContinue
        if ($t) {
            $info = Get-ScheduledTaskInfo -TaskName $name
            Write-Host "$name : State=$($t.State) LastResult=$($info.LastTaskResult) NextRun=$($info.NextRunTime)"
        } else {
            Write-Host "$name : not installed"
        }
    }
    exit 0
}

if ($Uninstall) {
    Remove-ScheduledTaskSafe -Name $TaskServer
    Remove-ScheduledTaskSafe -Name $TaskTunnel
    Write-Host "Autostart tasks removed."
    exit 0
}

$python = Get-Command python -ErrorAction SilentlyContinue
if (-not $python) {
    throw "Python not found. Install Python 3 first."
}
if (-not (Test-Path $ServerBat)) {
    throw "Missing: $ServerBat"
}

Remove-ScheduledTaskSafe -Name $TaskServer
New-ServerTask
Write-TaskLog -Path $ServerLog -Message "Scheduled task installed"

if ($Tunnel) {
    if (-not (Test-Path $TunnelPs1)) { throw "Missing: $TunnelPs1" }
    Remove-ScheduledTaskSafe -Name $TaskTunnel
    New-TunnelTask
    Write-TaskLog -Path $TunnelLog -Message "Scheduled task installed"
}

Write-Host ""
Write-Host "Done. Server will start automatically when you log in to Windows."
Write-Host "It does NOT depend on Cursor."
Write-Host ""
Write-Host "Start now (optional):"
Write-Host "  schtasks /Run /TN $TaskServer"
if ($Tunnel) {
    Write-Host "  schtasks /Run /TN $TaskTunnel"
}
Write-Host ""
Write-Host "Local URL: http://127.0.0.1:8770/index.html"
Write-Host "Logs: $LogDir"
Write-Host "For a fixed public URL, see: release\稳定公网链接说明.md"
