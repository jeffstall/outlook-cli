<#
.SYNOPSIS
    Stop the running COM Bridge server.

.DESCRIPTION
    Finds the outlook-bridge process by name and stops it. No PID file is needed —
    the script discovers the process directly, so there's no stale data if the
    bridge crashes or is killed externally.

.PARAMETER Force
    Skip the confirmation prompt and stop immediately.

.EXAMPLE
    .\bridge-stop.ps1
    .\bridge-stop.ps1 -Force
#>
param(
    [switch]$Force
)

$ErrorActionPreference = "Stop"

# Find all outlook-bridge processes
$processes = Get-Process -Name "outlook-bridge" -ErrorAction SilentlyContinue

if (-not $processes -or $processes.Count -eq 0) {
    Write-Host "No running bridge process found." -ForegroundColor Yellow
    exit 0
}

# Display what we found
foreach ($proc in $processes) {
    Write-Host "Found bridge process: PID $($proc.Id), started $($proc.StartTime)" -ForegroundColor Cyan
}

if ($processes.Count -gt 1) {
    Write-Host "Multiple bridge processes found ($($processes.Count)). Stopping all." -ForegroundColor Yellow
}

# Confirm unless -Force
if (-not $Force) {
    $confirm = Read-Host "Stop bridge process(es)? [Y/n]"
    if ($confirm -and $confirm -notin @('y', 'Y', 'yes', 'Yes', '')) {
        Write-Host "Cancelled." -ForegroundColor Yellow
        exit 0
    }
}

# Stop each process
foreach ($proc in $processes) {
    try {
        Stop-Process -Id $proc.Id -Force
        Write-Host "Stopped bridge (PID: $($proc.Id))" -ForegroundColor Green
    } catch {
        Write-Warning "Failed to stop PID $($proc.Id): $_"
    }
}

Write-Host "Bridge stopped." -ForegroundColor Green
