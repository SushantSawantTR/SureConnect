<#
.SYNOPSIS
  Stops the background worker gracefully and (unless -StopOnly) removes the scheduled task.

.DESCRIPTION
  Creates worker\stop.request so binders in progress finish first, waits while a run is
  in progress (up to -MaxWaitMinutes, default 15), then ends and unregisters the task.
  Background jobs stay in jobs.json. The worker's files live in %LOCALAPPDATA%\SurePrepBinderMCP.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File scripts\uninstall_worker.ps1
  powershell -ExecutionPolicy Bypass -File scripts\uninstall_worker.ps1 -StopOnly
#>
param([string]$TaskName = "SurePrep Binder Worker", [switch]$StopOnly, [int]$MaxWaitMinutes = 15)

$ErrorActionPreference = "Stop"
$WorkerDir  = Join-Path (Join-Path $env:LOCALAPPDATA "SurePrepBinderMCP") "worker"   # must match config.default_data_dir()
$StatusFile = Join-Path $WorkerDir "status.json"

New-Item -ItemType Directory -Force -Path $WorkerDir | Out-Null
Set-Content -Path (Join-Path $WorkerDir "stop.request") -Value (Get-Date -Format s)
Write-Host "Stop requested - waiting for binders in progress to finish (max $MaxWaitMinutes minutes)..."

$Deadline = (Get-Date).AddMinutes($MaxWaitMinutes)
$State = $null
do {
  Start-Sleep -Seconds 3
  if (Test-Path $StatusFile) {
    try { $State = (Get-Content $StatusFile -Raw | ConvertFrom-Json).state } catch { }
  }
  if ($State -eq "stopping") { Write-Host "  ...finishing binders in progress" }
} while ($State -ne "stopped" -and (Get-Date) -lt $Deadline)
Write-Host "Worker state: $State"
if ($State -ne "stopped") {
  Write-Warning "The worker did not stop in time. Ending it now: a binder in progress may be left unsubmitted - check FileRoom and the run's Results.xlsx."
}

$Task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($Task) {
  Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
  if (-not $StopOnly) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Scheduled task '$TaskName' removed."
  } else {
    Write-Host "Worker stopped. Start again with: Start-ScheduledTask -TaskName '$TaskName'"
  }
} else {
  Write-Host "Scheduled task '$TaskName' not found."
}
