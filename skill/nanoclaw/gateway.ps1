<#
.SYNOPSIS
    Start the outlook-cli email channel for NanoClaw.

.DESCRIPTION
    Starts outlook-cli as a real-time email channel for NanoClaw:
    - Outputs JSONL events to stdout for NanoClaw to consume as a channel
    - Uses webhook mode (via cloudflared tunnel) for near-instant delivery (~1-5s)
    - Falls back to fast-poll mode (5s adaptive) if no tunnel tool is available
    - Includes calendar events by default (use -NoCalendar to disable)
    - Handles subscription renewal, reconciliation, and graceful shutdown

    This script is designed to be run as a process channel inside a NanoClaw
    container. No manual watcher configuration or job files are needed.

.PARAMETER OutlookCliBin
    Path to the outlook-cli binary. Defaults to OUTLOOK_CLI_BIN env var or 'outlook-cli' on PATH.

.PARAMETER Account
    Account alias to watch. Defaults to 'nanoclaw'.

.PARAMETER Folder
    Mail folder to watch. Defaults to 'Inbox'.

.PARAMETER Tunnel
    Tunnel tool for webhook mode: cloudflared (default), localtunnel, ngrok.

.PARAMETER Mode
    Force a specific watch mode: webhook, fast-poll, or auto (default).
    'auto' uses webhook if a tunnel tool is available, otherwise fast-poll.

.PARAMETER NoCalendar
    Exclude calendar events from the watch output.

.PARAMETER Port
    Local port for the webhook server. Defaults to a random available port.

.EXAMPLE
    .\gateway.ps1 -OutlookCliBin "C:\tools\outlook-cli.exe"

.EXAMPLE
    .\gateway.ps1 -Mode fast-poll -Account work -NoCalendar

.EXAMPLE
    # Run as a NanoClaw channel (stdout JSONL consumed by NanoClaw):
    .\gateway.ps1 -OutlookCliBin "C:\tools\outlook-cli.exe" -Account nanoclaw
#>

param(
    [string]$OutlookCliBin,
    [string]$Account = "nanoclaw",
    [string]$Folder = "Inbox",
    [string]$Tunnel = "cloudflared",
    [ValidateSet("webhook", "fast-poll", "auto")]
    [string]$Mode = "auto",
    [switch]$NoCalendar,
    [int]$Port = 0
)

$ErrorActionPreference = "Stop"

# ── Resolve outlook-cli binary ───────────────────────────────────────────────

function Find-OutlookCli {
    param([string]$Explicit)

    if ($Explicit -and (Test-Path $Explicit)) { return (Resolve-Path $Explicit).Path }
    if ($Explicit) { Write-Error "outlook-cli not found at: $Explicit"; exit 1 }

    if ($env:OUTLOOK_CLI_BIN -and (Test-Path $env:OUTLOOK_CLI_BIN)) {
        return (Resolve-Path $env:OUTLOOK_CLI_BIN).Path
    }

    $onPath = Get-Command outlook-cli -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }

    $candidates = @(
        "$PSScriptRoot\..\..\publish\win-x64\outlook-cli.exe",
        "$PSScriptRoot\..\..\bin\outlook-cli.js"
    )
    foreach ($c in $candidates) {
        if (Test-Path $c) { return (Resolve-Path $c).Path }
    }

    Write-Error "outlook-cli not found. Set -OutlookCliBin or OUTLOOK_CLI_BIN env var."
    exit 1
}

$bin = Find-OutlookCli -Explicit $OutlookCliBin
$isNode = $bin -match "\.js$"

# ── Determine watch mode ────────────────────────────────────────────────────

if ($Mode -eq "auto") {
    $tunnelCmd = Get-Command $Tunnel -ErrorAction SilentlyContinue
    if ($tunnelCmd) {
        $Mode = "webhook"
    } else {
        $Mode = "fast-poll"
        [Console]::Error.WriteLine("⚠ $Tunnel not found — using fast-poll mode (5s adaptive)")
    }
}

# ── Build command arguments ─────────────────────────────────────────────────

$watchArgs = @(
    "watch",
    "--mode", $Mode,
    "--jsonl",
    "--folder", $Folder,
    "--account", $Account,
    "--heartbeat"
)

if ($NoCalendar) {
    $watchArgs += "--no-calendar"
}

if ($Mode -eq "webhook") {
    $watchArgs += @("--tunnel", $Tunnel)
    if ($Port -gt 0) {
        $watchArgs += @("--webhook-port", $Port)
    }
} elseif ($Mode -eq "fast-poll") {
    $watchArgs += @("--interval", "10")
}

# ── Start the watcher ──────────────────────────────────────────────────────

# Write startup info to stderr (stdout is reserved for JSONL events)
[Console]::Error.WriteLine("outlook-cli channel starting...")
[Console]::Error.WriteLine("  Binary:  $bin")
[Console]::Error.WriteLine("  Mode:    $Mode")
[Console]::Error.WriteLine("  Account: $Account")
[Console]::Error.WriteLine("  Folder:  $Folder")

# Pure stdout mode — NanoClaw reads JSONL directly from the process
if ($isNode) {
    node $bin @watchArgs
} else {
    & $bin @watchArgs
}
