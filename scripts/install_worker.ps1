<#
.SYNOPSIS
  Installs the SurePrep Binder background worker as a Windows scheduled task.

.DESCRIPTION
  The worker runs folder automation even when Claude Desktop is closed. It starts at
  logon (current user, no admin rights), restarts up to 3 times if it crashes, and runs
  without a console window (pythonw.exe). Jobs are added from chat with the
  add_background_job tool.

  Settings: the worker cannot see the Claude Desktop config "env" block. Put shared
  settings (SUREPREP_ALLOWED_ENVS, notification settings, ...) in the project's .env file.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\install_worker.ps1
#>
param([string]$TaskName = "SurePrep Binder Worker")

$ErrorActionPreference = "Stop"
$Root    = Split-Path -Parent $PSScriptRoot
$DataDir = Join-Path $env:LOCALAPPDATA "SurePrepBinderMCP"   # must match config.default_data_dir()
$Pythonw = Join-Path $Root "venv\Scripts\pythonw.exe"
$Worker  = Join-Path $Root "src\worker.py"

if (-not (Test-Path $Pythonw) -and (Test-Path (Join-Path $Root "lib"))) {
  # One-click (.mcpb) install: no venv - packages are in <root>\lib, so the PC's own Python is used.
  $Found = Get-Command pythonw.exe -ErrorAction SilentlyContinue
  if ($Found) { $Pythonw = $Found.Source }
}
if (-not (Test-Path $Pythonw)) { throw "Python not found at $Pythonw - create the venv first (see README, section 1)." }
if (-not (Test-Path $Worker))  { throw "Worker not found at $Worker" }

# Works for domain, local and Entra ID (AzureAD\...) accounts.
$User      = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$Action    = New-ScheduledTaskAction -Execute $Pythonw -Argument "`"$Worker`"" -WorkingDirectory $Root
$Trigger   = New-ScheduledTaskTrigger -AtLogOn -User $User
$Settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
               -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) `
               -ExecutionTimeLimit (New-TimeSpan -Seconds 0) -MultipleInstances IgnoreNew
$Principal = New-ScheduledTaskPrincipal -UserId $User -LogonType Interactive -RunLevel Limited

$StatusFile = Join-Path $DataDir "worker\status.json"
if (Test-Path $StatusFile) { Remove-Item $StatusFile -Force -ErrorAction SilentlyContinue }   # ignore an old run's status
$Started = Get-Date

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Principal $Principal `
  -Description "SurePrep Binder MCP background worker (folder automation without Claude Desktop)" -Force | Out-Null
Start-ScheduledTask -TaskName $TaskName

$Status = $null
for ($i = 0; $i -lt 20 -and -not $Status; $i++) {
  Start-Sleep -Seconds 2
  if (Test-Path $StatusFile) {
    try { $Status = Get-Content $StatusFile -Raw | ConvertFrom-Json } catch { $Status = $null }
  }
}
if ($Status) {
  Write-Host "Worker state: $($Status.state) (pid $($Status.pid), heartbeat $($Status.heartbeat))"
} else {
  Write-Host "Task '$TaskName' started, but the worker has not reported yet. Check $DataDir\logs\worker.log."
}
Write-Host "Installed. It starts automatically at logon. Remove with scripts\uninstall_worker.ps1"
