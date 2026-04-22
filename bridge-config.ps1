<#
.SYNOPSIS
    Configure the COM Bridge — manage shared secrets, accounts, and CLI registration.

.DESCRIPTION
    Sets up both sides of the bridge connection:
      1. Generates a cryptographically random 256-bit shared secret (or reuses existing)
      2. Writes ~/.outlook-cli/bridge.json (bridge server config)
      3. Registers a CLI account with provider: bridge via `outlook-cli account add`

    The same secret is used for HMAC request authentication and AES-256-GCM payload encryption.

    Account management:
      -AddAccount <alias>      Add a secondary Outlook store as a bridge account
      -RemoveAccount <alias>   Remove a secondary bridge account
      -ListAccounts            Show all configured bridge accounts and available stores

.PARAMETER Alias
    Account alias for the bridge account (default: "bridge").

.PARAMETER Port
    Bridge server port (default: 8465).

.PARAMETER BridgeUrl
    URL the CLI uses to reach the bridge. Default: http://localhost:<Port>.
    Override when the bridge is on a remote machine or behind a tunnel.

.PARAMETER RotateSecret
    Force generation of a new secret even if bridge.json already has one.

.PARAMETER AddAccount
    Add a secondary Outlook store as a new CLI account. Provide the desired alias.
    The bridge must be running. Queries /api/stores to discover available stores,
    lets you pick one, updates bridge.json, and registers the CLI account.

.PARAMETER RemoveAccount
    Remove a secondary bridge account. Removes from bridge.json's accounts map
    and unregisters the CLI account.

.PARAMETER ListAccounts
    List all configured bridge accounts from bridge.json and available Outlook stores.

.PARAMETER OutlookCliBin
    Path to the outlook-cli binary. Default: searches publish\win-x64, then PATH.

.EXAMPLE
    .\bridge-config.ps1
    .\bridge-config.ps1 -Alias work -Port 9080
    .\bridge-config.ps1 -RotateSecret
    .\bridge-config.ps1 -AddAccount personal
    .\bridge-config.ps1 -RemoveAccount personal
    .\bridge-config.ps1 -ListAccounts
#>
param(
    [string]$Alias = "bridge",
    [int]$Port = 8465,
    [string]$BridgeUrl = "",
    [string]$BridgeAccount = "",
    [switch]$RotateSecret,
    [string]$AddAccount = "",
    [string]$RemoveAccount = "",
    [switch]$ListAccounts,
    [string]$OutlookCliBin = ""
)

$ErrorActionPreference = "Stop"

# Resolve paths
$configDir = Join-Path $HOME ".outlook-cli"
$bridgeJsonPath = Join-Path $configDir "bridge.json"
$repoRoot = $PSScriptRoot

# Find outlook-cli binary
# WHY three-step lookup: in the dist package, outlook-cli.exe is in the same
# directory as this script. In the repo, it's in publish/win-x64/. Fall back to PATH.
if (-not $OutlookCliBin) {
    $localCli = Join-Path $repoRoot "outlook-cli.exe"
    $publishPath = Join-Path $repoRoot "publish\win-x64\outlook-cli.exe"
    if (Test-Path $localCli) {
        $OutlookCliBin = $localCli
    } elseif (Test-Path $publishPath) {
        $OutlookCliBin = $publishPath
    } else {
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

# ── Helper: compute HMAC auth header for bridge requests ─────────────
# WHY duplicate HMAC logic here: bridge-config.ps1 is a standalone script;
# it cannot import the C# BridgeSecurity class or Node.js modules.
# Format matches X-Bridge-Auth: hmac={base64},ts={unix},nonce={hex}
# Covers: METHOD|path|ts|nonce
function Get-BridgeAuthHeader {
    param(
        [string]$Method,
        [string]$Path,
        [string]$Secret
    )
    $ts = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds().ToString()
    $nonceBytes = [byte[]]::new(16)
    [System.Security.Cryptography.RandomNumberGenerator]::Fill($nonceBytes)
    $nonce = ($nonceBytes | ForEach-Object { '{0:x2}' -f $_ }) -join ''
    $message = "$Method|$Path|$ts|$nonce"
    $hmac = New-Object System.Security.Cryptography.HMACSHA256
    $hmac.Key = [System.Text.Encoding]::UTF8.GetBytes($Secret)
    $hash = $hmac.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($message))
    $hmacStr = [Convert]::ToBase64String($hash)
    return "hmac=$hmacStr,ts=$ts,nonce=$nonce"
}

# ── Helper: read bridge.json config ──────────────────────────────────
function Get-BridgeConfig {
    if (-not (Test-Path $bridgeJsonPath)) {
        return $null
    }
    try {
        return Get-Content $bridgeJsonPath -Raw | ConvertFrom-Json
    } catch {
        return $null
    }
}

# ── ListAccounts mode ────────────────────────────────────────────────
if ($ListAccounts) {
    $config = Get-BridgeConfig
    if (-not $config) {
        Write-Host "No bridge.json found. Run .\bridge-config.ps1 to set up the bridge." -ForegroundColor Yellow
        exit 0
    }

    $cfgPort = if ($config.port) { $config.port } else { 8465 }

    # Show configured accounts from bridge.json
    Write-Host ""
    Write-Host "Bridge Configuration ($bridgeJsonPath)" -ForegroundColor Cyan
    Write-Host "  Port: $cfgPort"
    Write-Host "  Mode: $($config.mode)"
    Write-Host ""

    # Configured secondary accounts
    $configHash = $config | ConvertTo-Json -Depth 4 | ConvertFrom-Json -AsHashtable
    $accounts = if ($configHash.ContainsKey("accounts")) { $configHash["accounts"] } else { $null }

    Write-Host "Configured Bridge Accounts:" -ForegroundColor Green
    if (-not $accounts -or $accounts.Count -eq 0) {
        Write-Host "  (none — only the default Outlook store is used)" -ForegroundColor DarkGray
        Write-Host "  Use -AddAccount <alias> to add a secondary mailbox." -ForegroundColor DarkGray
    } else {
        foreach ($name in $accounts.Keys) {
            $storeId = $accounts[$name].storeId

            # Show truncated storeId for readability
            $shortId = if ($storeId.Length -gt 20) { $storeId.Substring(0, 20) + "..." } else { $storeId }
            Write-Host "  $name -> storeId: $shortId" -ForegroundColor White
        }
    }

    # Try to query live stores from the bridge
    $secret = $config.bridgeSecret
    if ($secret) {
        $bridgeBaseUrl = "http://localhost:$cfgPort"
        Write-Host ""
        Write-Host "Available Outlook Stores:" -ForegroundColor Green
        $authHeader = Get-BridgeAuthHeader -Method "GET" -Path "/api/stores" -Secret $secret
        try {
            $stores = Invoke-RestMethod -Uri "$bridgeBaseUrl/api/stores" `
                -Headers @{ "X-Bridge-Auth" = $authHeader } -TimeoutSec 3 -ErrorAction Stop
            $storeList = @($stores)
            for ($i = 0; $i -lt $storeList.Count; $i++) {
                $s = $storeList[$i]
                $defaultTag = if ($s.isDefault) { " (default)" } else { "" }

                # Check if this store is already mapped
                $mapped = ""
                if ($accounts) {
                    foreach ($name in $accounts.Keys) {
                        if ($accounts[$name].storeId -eq $s.storeId) {
                            $mapped = " [mapped as '$name']"
                        }
                    }
                }
                Write-Host "  $($i + 1). $($s.displayName)$defaultTag$mapped" -ForegroundColor White
            }
        } catch {
            Write-Host "  (bridge not running — start with .\bridge-start.ps1 to see available stores)" -ForegroundColor DarkGray
        }
    }

    Write-Host ""
    exit 0
}

# ── RemoveAccount mode ───────────────────────────────────────────────
if ($RemoveAccount) {
    $config = Get-BridgeConfig
    if (-not $config) {
        Write-Error "No bridge.json found at $bridgeJsonPath."
        exit 1
    }

    $configHash = $config | ConvertTo-Json -Depth 4 | ConvertFrom-Json -AsHashtable
    $accounts = if ($configHash.ContainsKey("accounts")) { $configHash["accounts"] } else { @{} }

    # Remove from bridge.json accounts map
    if ($accounts.ContainsKey($RemoveAccount)) {
        $accounts.Remove($RemoveAccount)
        $configHash["accounts"] = $accounts
        $bridgeJson = $configHash | ConvertTo-Json -Depth 4
        Set-Content -Path $bridgeJsonPath -Value $bridgeJson -Encoding UTF8
        Write-Host "Removed '$RemoveAccount' from bridge.json accounts map." -ForegroundColor Green
    } else {
        Write-Host "Account '$RemoveAccount' not found in bridge.json accounts map (may be the default store)." -ForegroundColor Yellow
    }

    # Remove the CLI account
    Write-Host "Removing CLI account '$RemoveAccount'..." -ForegroundColor Cyan
    & $OutlookCliBin account remove $RemoveAccount 2>&1 | Out-Host

    if ($LASTEXITCODE -ne 0) {
        Write-Warning "CLI account '$RemoveAccount' may not exist or was already removed."
    } else {
        Write-Host "Removed CLI account '$RemoveAccount'." -ForegroundColor Green
    }

    Write-Host ""
    Write-Host "=== Account Removed ===" -ForegroundColor Green
    Write-Host "  Alias: $RemoveAccount"
    Write-Host ""
    exit 0
}

# ── AddAccount mode: add a secondary Outlook store ───────────────────
if ($AddAccount) {
    # Read existing bridge.json (required for secret and port)
    if (-not (Test-Path $bridgeJsonPath)) {
        Write-Error "No bridge.json found at $bridgeJsonPath. Run .\bridge-config.ps1 first."
        exit 1
    }

    $existingConfig = Get-Content $bridgeJsonPath -Raw | ConvertFrom-Json
    $secret = $existingConfig.bridgeSecret
    if (-not $secret) {
        Write-Error "No bridgeSecret in bridge.json. Run .\bridge-config.ps1 to generate one."
        exit 1
    }
    $cfgPort = if ($existingConfig.port) { $existingConfig.port } else { 8465 }
    $bridgeBaseUrl = "http://localhost:$cfgPort"

    # Query the bridge for available stores
    Write-Host "Querying bridge for available Outlook stores..." -ForegroundColor Cyan
    $authHeader = Get-BridgeAuthHeader -Method "GET" -Path "/api/stores" -Secret $secret
    try {
        $stores = Invoke-RestMethod -Uri "$bridgeBaseUrl/api/stores" `
            -Headers @{ "X-Bridge-Auth" = $authHeader } -ErrorAction Stop
    } catch {
        Write-Error "Failed to reach bridge at $bridgeBaseUrl. Is it running? Start with .\bridge-start.ps1"
        exit 1
    }

    if (-not $stores -or @($stores).Count -eq 0) {
        Write-Error "No Outlook stores found. Check that Outlook is open and connected."
        exit 1
    }

    # Display available stores
    Write-Host ""
    Write-Host "Available Outlook stores:" -ForegroundColor Green
    Write-Host ""
    $storeList = @($stores)
    for ($i = 0; $i -lt $storeList.Count; $i++) {
        $s = $storeList[$i]
        $defaultTag = if ($s.isDefault) { " (default)" } else { "" }
        Write-Host "  $($i + 1). $($s.displayName)$defaultTag" -ForegroundColor White
    }
    Write-Host ""

    # Let user pick
    $choice = Read-Host "Select store number for '$AddAccount' (1-$($storeList.Count))"
    $choiceNum = [int]$choice
    if ($choiceNum -lt 1 -or $choiceNum -gt $storeList.Count) {
        Write-Error "Invalid choice: $choice"
        exit 1
    }
    $selectedStore = $storeList[$choiceNum - 1]
    $selectedStoreId = $selectedStore.storeId
    $selectedDisplayName = $selectedStore.displayName

    Write-Host ""
    Write-Host "Selected: $selectedDisplayName" -ForegroundColor Green

    # Update bridge.json with the accounts mapping
    # WHY preserve existing config: bridge.json may have other settings (sendControls, etc.)
    # We merge the new account into the existing accounts map.
    $configObj = Get-Content $bridgeJsonPath -Raw | ConvertFrom-Json -AsHashtable
    if (-not $configObj.ContainsKey("accounts")) {
        $configObj["accounts"] = @{}
    }
    $configObj["accounts"][$AddAccount] = @{ storeId = $selectedStoreId }

    $bridgeJson = $configObj | ConvertTo-Json -Depth 4
    Set-Content -Path $bridgeJsonPath -Value $bridgeJson -Encoding UTF8
    Write-Host "Updated $bridgeJsonPath with account '$AddAccount' -> $selectedDisplayName" -ForegroundColor Green

    # Register the CLI account with --bridge-account
    Write-Host "`nRegistering CLI account '$AddAccount'..." -ForegroundColor Cyan
    $addArgs = @("account", "add", $AddAccount,
        "--client-id", "not-used",
        "--provider", "bridge",
        "--bridge-url", $bridgeBaseUrl,
        "--bridge-secret", $secret,
        "--bridge-account", $AddAccount)
    & $OutlookCliBin @addArgs

    if ($LASTEXITCODE -ne 0) {
        Write-Error "Failed to register CLI account. Exit code: $LASTEXITCODE"
        exit 1
    }

    # Summary
    Write-Host ""
    Write-Host "=== Account Added ===" -ForegroundColor Green
    Write-Host "  CLI alias:      $AddAccount"
    Write-Host "  Outlook store:  $selectedDisplayName"
    Write-Host "  Bridge account: $AddAccount (in bridge.json)"
    Write-Host ""
    Write-Host "Usage: outlook-cli mail inbox --account $AddAccount" -ForegroundColor Yellow
    exit 0
}

# ── Default mode: initial bridge setup ───────────────────────────────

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
# WHY preserve existing accounts: if user already added secondary accounts,
# we must not blow them away when reconfiguring the primary.
$bridgeConfig = [ordered]@{
    bridgeSecret = $secret
    port         = $Port
    bind         = "localhost"
    mode         = "full"
}
if ($existingConfig) {
    try {
        $existingHash = $existingConfig | ConvertTo-Json -Depth 4 | ConvertFrom-Json -AsHashtable
        if ($existingHash.ContainsKey("accounts") -and $existingHash["accounts"].Count -gt 0) {
            $bridgeConfig["accounts"] = $existingHash["accounts"]
        }
    } catch { }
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
Write-Host "Note: The bridge account email will be auto-discovered on first ``account list``" -ForegroundColor DarkGray
Write-Host "      while the bridge is running." -ForegroundColor DarkGray
Write-Host ""

# Ensure the script's directory is on PATH so outlook-cli and outlook-bridge are findable.
# WHY check both layouts: in the repo, binaries are in publish/win-x64/; in the dist
# package, they're in the same directory as this script.
$binDir = $repoRoot
$publishDir = Join-Path $repoRoot "publish\win-x64"
if (Test-Path (Join-Path $publishDir "outlook-cli.exe")) {
    $binDir = $publishDir
}
$userPath = [Environment]::GetEnvironmentVariable("PATH", "User")
if ($userPath -notlike "*$binDir*") {
    [Environment]::SetEnvironmentVariable("PATH", "$binDir;$userPath", "User")
    $env:PATH = "$binDir;$env:PATH"
    Write-Host "Added $binDir to PATH." -ForegroundColor Cyan
}

Write-Host "Next: Run .\bridge-start.ps1 to start the bridge server." -ForegroundColor Yellow
Write-Host ""
Write-Host "Account management:" -ForegroundColor DarkGray
Write-Host "  .\bridge-config.ps1 -ListAccounts             # Show configured accounts" -ForegroundColor DarkGray
Write-Host "  .\bridge-config.ps1 -AddAccount <alias>       # Add secondary mailbox" -ForegroundColor DarkGray
Write-Host "  .\bridge-config.ps1 -RemoveAccount <alias>    # Remove secondary mailbox" -ForegroundColor DarkGray
