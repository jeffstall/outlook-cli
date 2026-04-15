<#
.SYNOPSIS
    Set up outlook-cli for OpenClaw gateway integration.

.DESCRIPTION
    Configures outlook-cli for use with OpenClaw:
    - Validates or installs outlook-cli
    - Configures the Azure app client ID
    - Authenticates the user (browser or device code)
    - Verifies connectivity to Microsoft Graph
    - Optionally installs cloudflared for webhook mode

.PARAMETER ClientId
    Azure App Registration client ID. Required for first-time setup.

.PARAMETER OutlookCliBin
    Path to the outlook-cli binary (native .exe or node entry point).
    Defaults to 'outlook-cli' on PATH, then checks common locations.

.PARAMETER AccountAlias
    Account alias to configure. Defaults to 'openclaw'.

.PARAMETER Tenant
    Azure tenant ID or domain. Defaults to 'common' (works for personal + work accounts).

.PARAMETER DeviceCode
    Use device code flow instead of browser login (for headless servers).

.PARAMETER SkipTunnel
    Skip cloudflared installation check (will use fast-poll instead of webhook).

.EXAMPLE
    .\setup.ps1 -ClientId "e5601814-c051-42e4-a940-f2de872c8747" -OutlookCliBin "C:\tools\outlook-cli.exe"

.EXAMPLE
    .\setup.ps1 -ClientId "e5601814-..." -DeviceCode -SkipTunnel
#>

param(
    [Parameter(Mandatory=$true)]
    [string]$ClientId,

    [string]$OutlookCliBin,
    [string]$AccountAlias = "openclaw",
    [string]$Tenant = "common",
    [switch]$DeviceCode,
    [switch]$SkipTunnel
)

$ErrorActionPreference = "Stop"

# ── Resolve outlook-cli binary ───────────────────────────────────────────────

function Find-OutlookCli {
    param([string]$Explicit)

    if ($Explicit) {
        if (Test-Path $Explicit) { return (Resolve-Path $Explicit).Path }
        Write-Error "outlook-cli not found at: $Explicit"
        exit 1
    }

    # Check PATH
    $onPath = Get-Command outlook-cli -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }

    # Check OUTLOOK_CLI_BIN env var
    if ($env:OUTLOOK_CLI_BIN -and (Test-Path $env:OUTLOOK_CLI_BIN)) {
        return (Resolve-Path $env:OUTLOOK_CLI_BIN).Path
    }

    # Check common Windows locations
    $candidates = @(
        "$PSScriptRoot\..\..\publish\win-x64\outlook-cli.exe",
        "$PSScriptRoot\..\..\bin\outlook-cli.js"
    )
    foreach ($c in $candidates) {
        if (Test-Path $c) { return (Resolve-Path $c).Path }
    }

    Write-Error @"
outlook-cli not found. Provide the path with -OutlookCliBin:
  .\setup.ps1 -ClientId $ClientId -OutlookCliBin "C:\path\to\outlook-cli.exe"

Or set OUTLOOK_CLI_BIN environment variable.
Download from: https://github.com/jeffstall/outlook-cli
"@
    exit 1
}

$bin = Find-OutlookCli -Explicit $OutlookCliBin

# Determine if this is a Node.js entry point or native binary
$isNode = $bin -match "\.js$"
function Invoke-OutlookCli {
    param([string[]]$Args)
    if ($isNode) {
        & node $bin @Args
    } else {
        & $bin @Args
    }
}

Write-Host ""
Write-Host "╔══════════════════════════════════════════════════╗" -ForegroundColor Cyan
Write-Host "║   outlook-cli — OpenClaw Gateway Setup           ║" -ForegroundColor Cyan
Write-Host "╚══════════════════════════════════════════════════╝" -ForegroundColor Cyan
Write-Host ""
Write-Host "Binary: $bin"
Write-Host ""

# ── Step 1: Verify outlook-cli works ────────────────────────────────────────

Write-Host "Step 1/4: Verifying outlook-cli..." -ForegroundColor Yellow
$version = Invoke-OutlookCli @("--version") 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Error "outlook-cli failed to run. Output: $version"
    exit 1
}
Write-Host "  ✓ outlook-cli $version" -ForegroundColor Green

# ── Step 2: Configure account ───────────────────────────────────────────────

Write-Host "Step 2/4: Configuring account '$AccountAlias'..." -ForegroundColor Yellow
Invoke-OutlookCli @("account", "add", $AccountAlias, "--client-id", $ClientId, "--tenant", $Tenant) 2>&1 | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host "  (Account may already exist — continuing)" -ForegroundColor DarkYellow
}
Write-Host "  ✓ Account '$AccountAlias' configured" -ForegroundColor Green

# ── Step 3: Authenticate ───────────────────────────────────────────────────

Write-Host "Step 3/4: Authenticating..." -ForegroundColor Yellow
$authArgs = @("auth", "login", "--account", $AccountAlias)
if ($DeviceCode) {
    $authArgs += "--device-code"
    Write-Host "  Using device code flow (follow the instructions below):"
}

Invoke-OutlookCli $authArgs
if ($LASTEXITCODE -ne 0) {
    Write-Error "Authentication failed. Run with -DeviceCode if you don't have a browser."
    exit 1
}
Write-Host "  ✓ Authenticated" -ForegroundColor Green

# ── Step 4: Verify Graph API access ────────────────────────────────────────

Write-Host "Step 4/4: Verifying Microsoft Graph access..." -ForegroundColor Yellow
$status = Invoke-OutlookCli @("auth", "status", "--account", $AccountAlias, "--json") 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Error "Cannot verify authentication: $status"
    exit 1
}
Write-Host "  ✓ Microsoft Graph access confirmed" -ForegroundColor Green

# ── Check for cloudflared ──────────────────────────────────────────────────

if (-not $SkipTunnel) {
    Write-Host ""
    Write-Host "Checking for cloudflared (needed for webhook mode)..." -ForegroundColor Yellow
    $cfPath = Get-Command cloudflared -ErrorAction SilentlyContinue
    if ($cfPath) {
        Write-Host "  ✓ cloudflared found: $($cfPath.Source)" -ForegroundColor Green
        Write-Host "  Gateway will use webhook mode (near-instant notifications)" -ForegroundColor Green
    } else {
        Write-Host "  ⚠ cloudflared not found" -ForegroundColor DarkYellow
        Write-Host "  Gateway will use fast-poll mode (5-second adaptive polling)" -ForegroundColor DarkYellow
        Write-Host ""
        Write-Host "  To enable webhook mode (recommended for production):" -ForegroundColor DarkYellow
        Write-Host "    winget install --id Cloudflare.cloudflared" -ForegroundColor White
        Write-Host "  Or download from: https://developers.cloudflare.com/cloudflare-one/connections/connect-apps/install-and-setup/" -ForegroundColor White
    }
}

# ── Done ────────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Green
Write-Host "  Setup complete!" -ForegroundColor Green
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Green
Write-Host ""
Write-Host "Start the OpenClaw email gateway:" -ForegroundColor Cyan
Write-Host "  .\skill\openclaw\gateway.ps1 -OutlookCliBin `"$bin`"" -ForegroundColor White
Write-Host ""
Write-Host "Or use outlook-cli directly:" -ForegroundColor Cyan
if ($isNode) {
    Write-Host "  node $bin mail inbox --account $AccountAlias" -ForegroundColor White
} else {
    Write-Host "  $bin mail inbox --account $AccountAlias" -ForegroundColor White
}
Write-Host ""
