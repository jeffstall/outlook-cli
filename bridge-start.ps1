<#
.SYNOPSIS
    Start the COM Bridge server and verify it's healthy.

.DESCRIPTION
    Launches outlook-bridge.exe from the publish-bridge directory, waits for the
    health endpoint to respond, and displays connection status.

.PARAMETER BridgePath
    Path to the publish-bridge directory. Default: publish-bridge\ relative to this script.

.PARAMETER HealthTimeout
    Seconds to wait for the health endpoint before giving up (default: 15).

.PARAMETER NoHealthCheck
    Skip the health check (useful when bridge connects to Outlook interactively).

.EXAMPLE
    .\bridge-start.ps1
    .\bridge-start.ps1 -BridgePath "C:\tools\publish-bridge"
    .\bridge-start.ps1 -NoHealthCheck
#>
param(
    [string]$BridgePath = "",
    [int]$HealthTimeout = 15,
    [switch]$NoHealthCheck
)

$ErrorActionPreference = "Stop"

# ── Check for already-running bridge ─────────────────────────────────
# WHY check both process and port: a stale non-bridge process could be on the port,
# or a bridge from a different install path could be running. Either case should block.
$existingBridge = Get-Process -Name "outlook-bridge" -ErrorAction SilentlyContinue
if ($existingBridge) {
    Write-Host "Bridge is already running (PID: $($existingBridge.Id))." -ForegroundColor Yellow
    Write-Host "Use .\bridge-stop.ps1 to stop it first, or connect to the existing instance." -ForegroundColor Yellow
    exit 0
}

# ── Ensure Outlook Classic is running (minimized) ────────────────────
# WHY auto-launch: The COM Bridge requires an active Outlook process to
# communicate with. If Outlook isn't running, COM's Activator.CreateInstance
# will start it — but as a normal window. Pre-launching minimized gives
# the user a cleaner experience and ensures Outlook is fully initialized
# before the bridge attempts to connect.
#
# WHY "OUTLOOK" process name: Outlook Classic uses "OUTLOOK" as its process
# name. The new Outlook (olk.exe) uses "olk" — we specifically need Classic.
$outlookProcess = Get-Process -Name "OUTLOOK" -ErrorAction SilentlyContinue
if (-not $outlookProcess) {
    Write-Host "Outlook Classic is not running. Starting minimized..." -ForegroundColor Cyan

    # WHY Start-Process with -WindowStyle Minimized: This starts Outlook
    # in the system tray area. The user can open it later if needed, but
    # it won't take focus away from the terminal.
    $outlookPath = "${env:ProgramFiles}\Microsoft Office\root\Office16\OUTLOOK.EXE"
    $outlookPathX86 = "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OUTLOOK.EXE"

    if (Test-Path $outlookPath) {
        Start-Process -FilePath $outlookPath -WindowStyle Minimized
    } elseif (Test-Path $outlookPathX86) {
        Start-Process -FilePath $outlookPathX86 -WindowStyle Minimized
    } else {
        # Try the Start Menu shortcut as a fallback (works with Microsoft 365)
        try {
            Start-Process "outlook" -WindowStyle Minimized -ErrorAction Stop
        } catch {
            Write-Warning "Could not find Outlook Classic. The bridge requires Outlook Desktop."
            Write-Warning "Install Outlook Classic or start it manually before running bridge-start.ps1."
        }
    }

    # WHY 5 second wait: Outlook needs time to initialize its COM server.
    # Without this delay, the bridge may connect before Outlook finishes
    # loading profiles, causing intermittent COM errors.
    Write-Host "Waiting for Outlook to initialize..." -ForegroundColor Cyan
    Start-Sleep -Seconds 5

    # Verify Outlook actually started
    $outlookProcess = Get-Process -Name "OUTLOOK" -ErrorAction SilentlyContinue
    if ($outlookProcess) {
        Write-Host "Outlook Classic started (PID: $($outlookProcess.Id))" -ForegroundColor Green
    } else {
        Write-Warning "Outlook may not have started. The bridge will attempt to connect anyway."
    }
} else {
    Write-Host "Outlook Classic is running (PID: $($outlookProcess.Id))" -ForegroundColor Green
}

# Resolve bridge executable path
# WHY two-step lookup: in the dist package, outlook-bridge.exe is in the same
# directory as this script. In the repo, it's in publish-bridge/.
if (-not $BridgePath) {
    $localBridge = Join-Path $PSScriptRoot "outlook-bridge.exe"
    if (Test-Path $localBridge) {
        $BridgePath = $PSScriptRoot
    } else {
        $BridgePath = Join-Path $PSScriptRoot "publish-bridge"
    }
}
$bridgeExe = Join-Path $BridgePath "outlook-bridge.exe"

if (-not (Test-Path $bridgeExe)) {
    Write-Error "Bridge executable not found at: $bridgeExe`nBuild with: dotnet publish src/bridge -c Release -o publish-bridge"
    exit 1
}

# Read port from bridge.json so we know where to health-check
$configDir = Join-Path $HOME ".outlook-cli"
$bridgeJsonPath = Join-Path $configDir "bridge.json"
$port = 8465

if (Test-Path $bridgeJsonPath) {
    try {
        $config = Get-Content $bridgeJsonPath -Raw | ConvertFrom-Json
        if ($config.port) { $port = $config.port }
    } catch {
        Write-Warning "Failed to read bridge.json, using default port $port"
    }
} else {
    Write-Warning "No bridge.json found. Run .\bridge-config.ps1 first to configure."
    Write-Warning "Starting with defaults (port $port, no authentication)."
}

Write-Host "Starting COM Bridge..." -ForegroundColor Cyan
Write-Host "  Executable: $bridgeExe"
Write-Host "  Port: $port"
Write-Host ""

# Check if port is already in use (catches non-bridge processes on our port)
$portInUse = Get-NetTCPConnection -LocalPort $port -ErrorAction SilentlyContinue
if ($portInUse) {
    $pid = $portInUse[0].OwningProcess
    $procName = (Get-Process -Id $pid -ErrorAction SilentlyContinue).ProcessName
    Write-Host "Port $port is already in use by process '$procName' (PID: $pid)." -ForegroundColor Red
    Write-Host "Stop the process or use a different port in ~/.outlook-cli/bridge.json." -ForegroundColor Yellow
    exit 1
}

# Start the bridge process
$process = Start-Process -FilePath $bridgeExe -WorkingDirectory $BridgePath -PassThru -NoNewWindow

if (-not $process -or $process.HasExited) {
    Write-Error "Failed to start bridge process."
    exit 1
}

Write-Host "Bridge process started (PID: $($process.Id))" -ForegroundColor Green

if ($NoHealthCheck) {
    Write-Host ""
    Write-Host "Skipped health check. Verify manually:" -ForegroundColor Yellow
    Write-Host "  Invoke-RestMethod http://localhost:$port/health"
    exit 0
}

# Wait for health endpoint
$healthUrl = "http://localhost:$port/health"
Write-Host "Waiting for health endpoint ($healthUrl)..." -ForegroundColor Cyan

$startTime = Get-Date
$healthy = $false

while (((Get-Date) - $startTime).TotalSeconds -lt $HealthTimeout) {
    if ($process.HasExited) {
        Write-Error "Bridge process exited unexpectedly (exit code: $($process.ExitCode))."
        exit 1
    }

    try {
        $response = Invoke-RestMethod -Uri $healthUrl -TimeoutSec 2 -ErrorAction Stop
        $healthy = $true
        break
    } catch {
        Start-Sleep -Milliseconds 500
    }
}

if (-not $healthy) {
    Write-Warning "Health check timed out after ${HealthTimeout}s. Bridge may still be starting."
    Write-Host "Check manually: Invoke-RestMethod $healthUrl"
    exit 1
}

# Display health status
Write-Host ""
Write-Host "=== Bridge Running ===" -ForegroundColor Green
Write-Host "  PID:      $($process.Id)"
Write-Host "  Port:     $port"
Write-Host "  Status:   $($response.status)"
if ($response.outlook) {
    Write-Host "  Outlook:  $($response.outlook)"
}
if ($response.mode) {
    Write-Host "  Mode:     $($response.mode)"
}
Write-Host ""
Write-Host "To stop: Stop-Process -Id $($process.Id)" -ForegroundColor Yellow
