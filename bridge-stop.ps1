<#
.SYNOPSIS
    Stop the running COM Bridge server.

.DESCRIPTION
    Finds the outlook-bridge process owned by the current user and stops it.
    No PID file is needed — the script discovers the process directly, so there's
    no stale data if the bridge crashes or is killed externally.

.PARAMETER Force
    Kept for backward compatibility (stop is now always immediate).

.EXAMPLE
    .\bridge-stop.ps1
#>
param(
    [switch]$Force
)

$ErrorActionPreference = "Stop"
$currentUser = $env:USERNAME

# Find outlook-bridge processes owned by the current user
# WHY filter by user: on shared machines, we should only stop our own bridge.
$processes = Get-Process -Name "outlook-bridge" -IncludeUserName -ErrorAction SilentlyContinue |
    Where-Object { $_.UserName -like "*\$currentUser" -or $_.UserName -eq $currentUser }

if (-not $processes -or @($processes).Count -eq 0) {
    Write-Host "No running bridge process found for $currentUser." -ForegroundColor Yellow
    exit 0
}

# Stop each process (no confirmation needed — they're our own processes)
foreach ($proc in @($processes)) {
    Write-Host "Found bridge process for ${currentUser}: PID $($proc.Id), started $($proc.StartTime)" -ForegroundColor Cyan
    try {
        Stop-Process -Id $proc.Id -Force
        Write-Host "Stopped bridge (PID: $($proc.Id))" -ForegroundColor Green
    } catch {
        Write-Warning "Failed to stop PID $($proc.Id): $_"
    }
}

Write-Host "Bridge stopped." -ForegroundColor Green
