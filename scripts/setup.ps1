<#
.SYNOPSIS
  One-step setup of the SurePrep Binder MCP server for Claude Desktop.

.DESCRIPTION
  Run once from the project folder (e.g. C:\BinderCreationMCPServer):
    powershell -ExecutionPolicy Bypass -File scripts\setup.ps1

  It:
    1. finds Python 3.11+ on this PC
    2. creates the virtual environment (venv) and installs the packages
    3. creates .env from .env.example (if you don't have one yet)
    4. checks the login window can open (tkinter)
    5. runs the automated tests (skip with -SkipTests)
    6. creates the DocumentDropBox folder
    7. adds the server to Claude Desktop's config (backup kept; skip with -NoClaudeConfig)

  Safe to run again (e.g. after an update): existing .env and logins are kept.
  No SurePrep credentials are asked for here - Claude opens a login window when you first choose an
  environment/domain in chat.
#>
param([switch]$SkipTests, [switch]$NoClaudeConfig)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root
Write-Host ""
Write-Host "=== SurePrep Binder MCP server - setup in $Root ===" -ForegroundColor Cyan

function Step($text) { Write-Host ""; Write-Host ">> $text" -ForegroundColor Cyan }

# 1. Python ---------------------------------------------------------------------------------
Step "Looking for Python 3.11 or newer"
$PyExe = $null; $PyPre = @()
foreach ($cand in @(@('py', '-3'), @('python'))) {
  $exe = $cand[0]; $pre = @($cand | Select-Object -Skip 1)
  if (-not (Get-Command $exe -ErrorAction SilentlyContinue)) { continue }
  try { $ver = & $exe @pre -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null } catch { continue }
  if ($LASTEXITCODE -eq 0 -and $ver) {
    $parts = $ver.Trim().Split('.')
    if ([int]$parts[0] -eq 3 -and [int]$parts[1] -ge 11) { $PyExe = $exe; $PyPre = $pre; Write-Host "   Found Python $ver ($exe)"; break }
  }
}
if (-not $PyExe) {
  throw "Python 3.11+ was not found. Install Python 3.13 (Company Portal or python.org - tick 'Add python.exe to PATH') and run this script again."
}

# 2. venv + packages ------------------------------------------------------------------------
$VenvPy = Join-Path $Root "venv\Scripts\python.exe"
if (-not (Test-Path $VenvPy)) {
  Step "Creating the virtual environment (venv)"
  & $PyExe @PyPre -m venv venv
  if ($LASTEXITCODE -ne 0) { throw "Could not create the virtual environment." }
} else {
  Step "Virtual environment already exists - reusing it"
}
Step "Installing packages (needs internet access to pypi.org)"
& $VenvPy -m pip install --upgrade pip --quiet
& $VenvPy -m pip install -r requirements.txt --quiet
if ($LASTEXITCODE -ne 0) {
  throw "Package installation failed. If you are on the corporate network, ask IT for the pip proxy / internal package index settings."
}
Write-Host "   Packages installed."

# 3. .env -----------------------------------------------------------------------------------
if (-not (Test-Path (Join-Path $Root ".env"))) {
  Copy-Item (Join-Path $Root ".env.example") (Join-Path $Root ".env")
  Step "Created .env from .env.example (defaults are fine to start with)"
} else {
  Step ".env already exists - kept unchanged"
}

# 4. login window check ---------------------------------------------------------------------
Step "Checking that the SurePrep login window can open"
$TkOk = $false
try {
  $ErrorActionPreference = "Continue"
  & $VenvPy -c "import tkinter; r = tkinter.Tk(); r.withdraw(); r.destroy()" 2>$null | Out-Null
  $TkOk = ($LASTEXITCODE -eq 0)
} catch { $TkOk = $false } finally { $ErrorActionPreference = "Stop" }
if ($TkOk) {
  Write-Host "   OK"
} else {
  Write-Warning "The login window (tkinter) is not available in this Python. Re-install Python with 'tcl/tk and IDLE' ticked, or save logins with: venv\Scripts\python.exe scripts\store_credentials.py --env stage --domain <FIRM> --test"
}

# 5. tests ----------------------------------------------------------------------------------
if (-not $SkipTests) {
  Step "Running the automated tests (about 10 seconds)"
  & $VenvPy -m pip install -r requirements-dev.txt --quiet
  & $VenvPy -m pytest -q
  if ($LASTEXITCODE -ne 0) { Write-Warning "Some tests failed - send the output above to the maintainer before using the server." }
}

# 6. drop folder ----------------------------------------------------------------------------
$Drop = Join-Path $Root "DocumentDropBox"
if (-not (Test-Path $Drop)) { New-Item -ItemType Directory -Path $Drop | Out-Null }
Step "Drop folder: $Drop"

# 7. Claude Desktop config ------------------------------------------------------------------
$ServerPy = Join-Path $Root "src\mcp_server.py"
$Snippet = @"
"sureprep-binder": {
  "command": "$($VenvPy.Replace('\','\\'))",
  "args": ["$($ServerPy.Replace('\','\\'))"]
}
"@
if (-not $NoClaudeConfig) {
  Step "Adding the server to Claude Desktop"
  $CfgDir = Join-Path $env:APPDATA "Claude"
  $CfgPath = Join-Path $CfgDir "claude_desktop_config.json"
  try {
    if (-not (Test-Path $CfgDir)) { New-Item -ItemType Directory -Path $CfgDir | Out-Null }
    $cfg = $null
    if (Test-Path $CfgPath) {
      $backup = "$CfgPath.backup-$(Get-Date -Format yyyyMMdd-HHmmss)"
      Copy-Item $CfgPath $backup
      Write-Host "   Backup of your current config: $backup"
      $raw = Get-Content $CfgPath -Raw
      if ($raw -and $raw.Trim()) { $cfg = $raw | ConvertFrom-Json }
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not ($cfg.PSObject.Properties.Name -contains 'mcpServers')) {
      $cfg | Add-Member -NotePropertyName 'mcpServers' -NotePropertyValue ([pscustomobject]@{})
    }
    $entry = [pscustomobject]@{ command = $VenvPy; args = @($ServerPy) }
    $cfg.mcpServers | Add-Member -NotePropertyName 'sureprep-binder' -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 32
    [System.IO.File]::WriteAllText($CfgPath, $json, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "   Done: 'sureprep-binder' now points to this folder (other servers in the config are unchanged)."
  } catch {
    Write-Warning "Could not update the Claude Desktop config automatically ($($_.Exception.Message))."
    Write-Host "   Add this entry under ""mcpServers"" yourself (Claude Desktop > Settings > Developer > Edit Config):"
    Write-Host $Snippet
  }
} else {
  Step "Skipped Claude Desktop config. Add this entry under ""mcpServers"":"
  Write-Host $Snippet
}

Write-Host ""
Write-Host "=== Setup complete ===" -ForegroundColor Green
Write-Host "Next:"
Write-Host "  1. Quit Claude Desktop from the system tray (right-click the Claude icon > Quit) and open it again."
Write-Host "  2. In Settings > Developer, 'sureprep-binder' should show 'Running'."
Write-Host "  3. In a new chat say e.g.  Stage <your domain>  - a login window opens for that domain's Client ID/Secret."
Write-Host "  See QUICKSTART.md for the rest."
