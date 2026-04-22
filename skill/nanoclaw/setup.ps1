<#
.SYNOPSIS
    Set up outlook-cli for NanoClaw container integration.

.DESCRIPTION
    Configures outlook-cli for use inside a NanoClaw container:
    - Validates or installs outlook-cli
    - Configures the Azure app client ID
    - Authenticates the user via device code flow (containers have no browser)
    - Sets OUTLOOK_CLI_PASSPHRASE for persistent token cache encryption

    This script uses device code flow by default since containers typically
    don't have a browser available.

.PARAMETER ClientId
    Azure App Registration client ID. Required for first-time setup.
    Falls back to OUTLOOK_CLI_CLIENT_ID environment variable if not provided.

.PARAMETER OutlookCliBin
    Path to the outlook-cli binary (native .exe or node entry point).
    Defaults to 'outlook-cli' on PATH, then checks common locations.

.PARAMETER AccountAlias
    Account alias to configure. Defaults to 'nanoclaw'.

.PARAMETER Tenant
    Azure tenant ID or domain. Defaults to 'common' (works for personal + work accounts).

.PARAMETER Passphrase
    Token cache passphrase for consistent encryption across container restarts.
    Falls back to OUTLOOK_CLI_PASSPHRASE environment variable if not provided.

.EXAMPLE
    .\setup.ps1 -ClientId "e5601814-c051-42e4-a940-f2de872c8747"

.EXAMPLE
    .\setup.ps1 -ClientId "e5601814-..." -Passphrase "my-secret" -OutlookCliBin "C:\tools\outlook-cli.exe"
#>

param(
    [string]$ClientId,

    [string]$OutlookCliBin,
    [string]$AccountAlias = "nanoclaw",
    [string]$Tenant = "common",
    [string]$Passphrase
)

$ErrorActionPreference = "Stop"

# ── Resolve client ID ────────────────────────────────────────────────────────

if (-not $ClientId) {
    $ClientId = $env:OUTLOOK_CLI_CLIENT_ID
}

if (-not $ClientId) {
    Write-Error "Error: -ClientId or OUTLOOK_CLI_CLIENT_ID is required"
    exit 1
}

# ── Set passphrase for consistent encryption in containers ───────────────────

if ($Passphrase) {
    $env:OUTLOOK_CLI_PASSPHRASE = $Passphrase
} elseif (-not $env:OUTLOOK_CLI_PASSPHRASE) {
    Write-Host "⚠ Warning: OUTLOOK_CLI_PASSPHRASE not set. Token cache encryption will use" -ForegroundColor DarkYellow
    Write-Host "  a machine-derived key that may change across container restarts." -ForegroundColor DarkYellow
    Write-Host "  Set -Passphrase or OUTLOOK_CLI_PASSPHRASE for reliable persistence." -ForegroundColor DarkYellow
}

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
Write-Host "║   outlook-cli — NanoClaw Container Setup         ║" -ForegroundColor Cyan
Write-Host "╚══════════════════════════════════════════════════╝" -ForegroundColor Cyan
Write-Host ""
Write-Host "Binary: $bin"
Write-Host ""

# ── Step 1: Verify outlook-cli works ────────────────────────────────────────

Write-Host "Step 1/3: Verifying outlook-cli..." -ForegroundColor Yellow
$version = Invoke-OutlookCli @("--version") 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Error "outlook-cli failed to run. Output: $version"
    exit 1
}
Write-Host "  ✓ outlook-cli $version" -ForegroundColor Green

# ── Step 2: Configure account ───────────────────────────────────────────────

Write-Host "Step 2/3: Configuring account '$AccountAlias'..." -ForegroundColor Yellow
Invoke-OutlookCli @("account", "add", $AccountAlias, "--client-id", $ClientId, "--tenant", $Tenant) 2>&1 | Out-Null
if ($LASTEXITCODE -ne 0) {
    Write-Host "  (Account may already exist — continuing)" -ForegroundColor DarkYellow
}
Write-Host "  ✓ Account '$AccountAlias' configured" -ForegroundColor Green

# ── Step 3: Authenticate (device code — containers have no browser) ─────────

Write-Host "Step 3/3: Authenticating via device code..." -ForegroundColor Yellow
Write-Host "  Follow the instructions below to complete authentication:"
Write-Host ""

$authArgs = @("auth", "login", "--account", $AccountAlias, "--device-code")

Invoke-OutlookCli $authArgs
if ($LASTEXITCODE -ne 0) {
    Write-Error "Authentication failed."
    exit 1
}
Write-Host "  ✓ Authenticated" -ForegroundColor Green

# ── Done ────────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Green
Write-Host "  Setup complete!" -ForegroundColor Green
Write-Host "═══════════════════════════════════════════════════" -ForegroundColor Green
Write-Host ""
Write-Host "Start the NanoClaw email channel:" -ForegroundColor Cyan
Write-Host "  .\skill\nanoclaw\gateway.ps1 -OutlookCliBin `"$bin`"" -ForegroundColor White
Write-Host ""
Write-Host "Or add to your NanoClaw container config:" -ForegroundColor Cyan
Write-Host "  channels:" -ForegroundColor White
Write-Host "    - name: outlook" -ForegroundColor White
Write-Host "      type: process" -ForegroundColor White
Write-Host "      command: /opt/outlook-cli/skill/nanoclaw/gateway.ps1" -ForegroundColor White
Write-Host "      format: jsonl" -ForegroundColor White
Write-Host ""
