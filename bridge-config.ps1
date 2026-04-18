<#
.SYNOPSIS
    Configure the COM Bridge — generate a shared secret, write bridge.json, and register a bridge account.

.DESCRIPTION
    Sets up both sides of the bridge connection:
      1. Generates a cryptographically random 256-bit shared secret (or reuses existing)
      2. Writes ~/.outlook-cli/bridge.json (bridge server config)
      3. Registers a CLI account with provider: bridge via `outlook-cli account add`

    The same secret is used for HMAC request authentication and AES-256-GCM payload encryption.

.PARAMETER Alias
    Account alias for the bridge account (default: "bridge").

.PARAMETER Port
    Bridge server port (default: 8465).

.PARAMETER BridgeUrl
    URL the CLI uses to reach the bridge. Default: http://localhost:<Port>.
    Override when the bridge is on a remote machine or behind a tunnel.

.PARAMETER RotateSecret
    Force generation of a new secret even if bridge.json already has one.

.PARAMETER OutlookCliBin
    Path to the outlook-cli binary. Default: searches publish\win-x64, then PATH.

.EXAMPLE
    .\bridge-config.ps1
    .\bridge-config.ps1 -Alias work-bridge -Port 9080
    .\bridge-config.ps1 -RotateSecret
#>
param(
    [string]$Alias = "bridge",
    [int]$Port = 8465,
    [string]$BridgeUrl = "",
    [string]$BridgeAccount = "",
    [switch]$RotateSecret,
    [string]$OutlookCliBin = ""
)

$ErrorActionPreference = "Stop"

# Resolve paths
$configDir = Join-Path $HOME ".outlook-cli"
$bridgeJsonPath = Join-Path $configDir "bridge.json"
$repoRoot = $PSScriptRoot

# Find outlook-cli binary
if (-not $OutlookCliBin) {
    $publishPath = Join-Path $repoRoot "publish\win-x64\outlook-cli.exe"
    if (Test-Path $publishPath) {
        $OutlookCliBin = $publishPath
    } else {
        # Fall back to PATH
        $OutlookCliBin = "outlook-cli"
    }
}

# Resolve the bridge URL from port if not explicitly set
if (-not $BridgeUrl) {
    $BridgeUrl = "http://localhost:$Port"
}

# Ensure config directory exists
if (-not (Test-Path $configDir)) {
    New-Item -ItemType Directory -Path $configDir -Force | Out-Null
}

# Load or generate the shared secret
$secret = ""
$existingConfig = $null

if ((Test-Path $bridgeJsonPath) -and (-not $RotateSecret)) {
    try {
        $existingConfig = Get-Content $bridgeJsonPath -Raw | ConvertFrom-Json
        if ($existingConfig.bridgeSecret) {
            $secret = $existingConfig.bridgeSecret
            Write-Host "Using existing secret from bridge.json" -ForegroundColor Cyan
        }
    } catch {
        Write-Warning "Failed to read existing bridge.json, generating new config."
    }
}

if (-not $secret) {
    # Generate a cryptographically random 32-byte (256-bit) hex secret
    $bytes = [byte[]]::new(32)
    [System.Security.Cryptography.RandomNumberGenerator]::Fill($bytes)
    $secret = ($bytes | ForEach-Object { '{0:x2}' -f $_ }) -join ''
    Write-Host "Generated new bridge secret" -ForegroundColor Green
}

# Write bridge.json (bridge server config)
$bridgeConfig = @{
    bridgeSecret = $secret
    port = $Port
    bind = "localhost"
    mode = "full"
}
$bridgeJson = $bridgeConfig | ConvertTo-Json -Depth 4
Set-Content -Path $bridgeJsonPath -Value $bridgeJson -Encoding UTF8
Write-Host "Wrote $bridgeJsonPath" -ForegroundColor Green

# Register the CLI account with provider: bridge
Write-Host "`nConfiguring CLI account '$Alias'..." -ForegroundColor Cyan
$addArgs = @("account", "add", $Alias,
    "--client-id", "not-used",
    "--provider", "bridge",
    "--bridge-url", $BridgeUrl,
    "--bridge-secret", $secret)
if ($BridgeAccount) {
    $addArgs += @("--bridge-account", $BridgeAccount)
}
& $OutlookCliBin @addArgs

if ($LASTEXITCODE -ne 0) {
    Write-Error "Failed to configure CLI account. Exit code: $LASTEXITCODE"
    exit 1
}

# Summary
Write-Host ""
Write-Host "=== Bridge Configuration Complete ===" -ForegroundColor Green
Write-Host "  Bridge config:  $bridgeJsonPath"
Write-Host "  Bridge port:    $Port"
Write-Host "  CLI account:    $Alias"
Write-Host "  Bridge URL:     $BridgeUrl"
Write-Host ""
Write-Host "Note: The bridge account email will be auto-discovered on first `account list`" -ForegroundColor DarkGray
Write-Host "      while the bridge is running." -ForegroundColor DarkGray
Write-Host ""

# Ensure the C# binary is on PATH (bridge provider requires the C# runtime)
$publishDir = Join-Path $repoRoot "publish\win-x64"
if (Test-Path (Join-Path $publishDir "outlook-cli.exe")) {
    $userPath = [Environment]::GetEnvironmentVariable("PATH", "User")
    if ($userPath -notlike "*$publishDir*") {
        [Environment]::SetEnvironmentVariable("PATH", "$publishDir;$userPath", "User")
        $env:PATH = "$publishDir;$env:PATH"
        Write-Host "Added $publishDir to PATH (bridge requires the C# runtime)." -ForegroundColor Cyan
    }
}

Write-Host "Next: Run .\bridge-start.ps1 to start the bridge server." -ForegroundColor Yellow
