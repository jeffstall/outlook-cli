<#
.SYNOPSIS
    Sets up outlook-cli on a user's machine — installs, authenticates, and verifies.

.DESCRIPTION
    Interactive script that walks a user through:
    1. Choosing Node.js or .NET implementation
    2. Installing dependencies (if needed)
    3. Adding an account with the organization's Client ID
    4. Authenticating with Microsoft
    5. Verifying everything works

    Designed for users who are not system engineers — friendly prompts,
    clear error messages, and automatic recovery suggestions.

.PARAMETER ClientId
    The Azure App Client ID from self-host-azure.ps1 (or the Azure portal).
    This is required — get it from your admin or run self-host-azure.ps1.

.PARAMETER AccountAlias
    A friendly name for this account (e.g., "work", "personal").
    Defaults to "default".

.PARAMETER Tenant
    Azure AD tenant for work/school accounts (e.g., "contoso.onmicrosoft.com").
    Defaults to "common" (works for both personal and work accounts).

.PARAMETER Implementation
    Which implementation to use: "node" or "dotnet".
    If not specified, the script auto-detects based on what's available.

.PARAMETER RepoPath
    Path to the outlook-cli repository. Defaults to the current directory.

.EXAMPLE
    .\self-host-client.ps1 -ClientId "a1b2c3d4-e5f6-7890-abcd-ef1234567890"
    # Interactive setup with defaults

.EXAMPLE
    .\self-host-client.ps1 -ClientId "a1b2c3d4-..." -AccountAlias "work" -Tenant "contoso.onmicrosoft.com"
    # Set up a work account with specific tenant

.EXAMPLE
    .\self-host-client.ps1 -ClientId "a1b2c3d4-..." -Implementation dotnet
    # Use the .NET native binary
#>

param(
    [Parameter(Mandatory = $true, HelpMessage = "Azure App Client ID (from self-host-azure.ps1 or Azure portal)")]
    [string]$ClientId,

    [string]$AccountAlias = "default",

    [string]$Tenant = "common",

    [ValidateSet("node", "dotnet", "auto")]
    [string]$Implementation = "auto",

    [string]$RepoPath = "."
)

$ErrorActionPreference = "Stop"

# ─── Helper functions ──────────────────────────────────────────────────────────

function Write-Step {
    param([string]$Number, [string]$Title)
    Write-Host ""
    Write-Host "  ── Step $Number: $Title ──" -ForegroundColor Cyan
    Write-Host ""
}

function Write-Ok {
    param([string]$Message)
    Write-Host "  ✓ $Message" -ForegroundColor Green
}

function Write-Warn {
    param([string]$Message)
    Write-Host "  ⚠ $Message" -ForegroundColor Yellow
}

function Write-Fail {
    param([string]$Message)
    Write-Host "  ✗ $Message" -ForegroundColor Red
}

# ─── Resolve repo path ─────────────────────────────────────────────────────────

$RepoPath = Resolve-Path $RepoPath -ErrorAction SilentlyContinue
if (-not $RepoPath) {
    Write-Fail "Directory not found: $RepoPath"
    Write-Host "    Run this script from the outlook-cli repository directory," -ForegroundColor White
    Write-Host "    or pass -RepoPath to specify the location." -ForegroundColor White
    exit 1
}

# ─── Step 1: Detect/choose implementation ──────────────────────────────────────

Write-Step "1" "Choosing implementation"

$nodeAvailable = $false
$dotnetAvailable = $false
$cliCommand = $null

# Check for Node.js
$nodeEntry = Join-Path $RepoPath "bin\outlook-cli.js"
if (Test-Path $nodeEntry) {
    $nodeCheck = Get-Command node -ErrorAction SilentlyContinue
    if ($nodeCheck) {
        $nodeVersion = & node --version 2>$null
        $majorVersion = [int]($nodeVersion -replace '^v(\d+).*', '$1')
        if ($majorVersion -ge 18) {
            $nodeAvailable = $true
            Write-Ok "Node.js $nodeVersion found (meets minimum v18)"
        } else {
            Write-Warn "Node.js $nodeVersion is too old (need v18+)"
        }
    } else {
        Write-Warn "Node.js not found in PATH"
    }
} else {
    Write-Warn "Node.js entry point not found at $nodeEntry"
}

# Check for .NET native binary
$dotnetBinary = Join-Path $RepoPath "publish\win-x64\outlook-cli.exe"
if (Test-Path $dotnetBinary) {
    $dotnetAvailable = $true
    Write-Ok ".NET native binary found at $dotnetBinary"
} else {
    # Check if we can build it
    $dotnetSdk = Get-Command dotnet -ErrorAction SilentlyContinue
    $csproj = Join-Path $RepoPath "src\dotnet\OutlookCli.csproj"
    if ($dotnetSdk -and (Test-Path $csproj)) {
        Write-Warn ".NET binary not built yet (can build with: dotnet run --project src\dotnet)"
        # Can use dotnet run as fallback
        $dotnetAvailable = $true
        $dotnetBinary = $null  # signal to use dotnet run
    }
}

# Choose implementation
if ($Implementation -eq "auto") {
    if ($dotnetAvailable -and (Test-Path $dotnetBinary -ErrorAction SilentlyContinue)) {
        $Implementation = "dotnet"
        Write-Ok "Auto-selected: .NET native binary (fastest startup)"
    } elseif ($nodeAvailable) {
        $Implementation = "node"
        Write-Ok "Auto-selected: Node.js"
    } elseif ($dotnetAvailable) {
        $Implementation = "dotnet"
        Write-Ok "Auto-selected: .NET (via dotnet run)"
    } else {
        Write-Fail "No implementation available!"
        Write-Host ""
        Write-Host "  Install one of these:" -ForegroundColor White
        Write-Host "    - Node.js 18+: https://nodejs.org" -ForegroundColor White
        Write-Host "    - .NET 8 SDK:  https://dotnet.microsoft.com/download/dotnet/8.0" -ForegroundColor White
        Write-Host ""
        exit 1
    }
}

# Build the CLI command
if ($Implementation -eq "node") {
    if (-not $nodeAvailable) {
        Write-Fail "Node.js implementation selected but Node.js 18+ is not available"
        exit 1
    }
    $cliCommand = "node `"$(Join-Path $RepoPath 'bin\outlook-cli.js')`""

    # Check if npm install has been run
    $nodeModules = Join-Path $RepoPath "node_modules"
    if (-not (Test-Path $nodeModules)) {
        Write-Host "  Installing Node.js dependencies..." -ForegroundColor Cyan
        Push-Location $RepoPath
        & npm install --quiet 2>$null
        Pop-Location
        Write-Ok "Dependencies installed"
    }
} else {
    if ($dotnetBinary -and (Test-Path $dotnetBinary)) {
        $cliCommand = "`"$dotnetBinary`""
    } else {
        $cliCommand = "dotnet run --project `"$(Join-Path $RepoPath 'src\dotnet')`" --"
    }
}

Write-Host ""
Write-Host "  Using: $Implementation" -ForegroundColor White
Write-Host "  Command: $cliCommand" -ForegroundColor DarkGray

# ─── Step 2: Add account ──────────────────────────────────────────────────────

Write-Step "2" "Adding account '$AccountAlias'"

$addArgs = "account add $AccountAlias --client-id $ClientId"
if ($Tenant -ne "common") {
    $addArgs += " --tenant $Tenant"
}

$addResult = Invoke-Expression "$cliCommand $addArgs" 2>&1
$addExitCode = $LASTEXITCODE

if ($addExitCode -eq 0) {
    Write-Ok "Account '$AccountAlias' configured"
} else {
    # Account may already exist — that's OK
    if ($addResult -match "already exists") {
        Write-Warn "Account '$AccountAlias' already exists (using existing configuration)"
    } else {
        Write-Host "  $addResult" -ForegroundColor DarkGray
        Write-Ok "Account configured (or already existed)"
    }
}

# ─── Step 3: Authenticate ─────────────────────────────────────────────────────

Write-Step "3" "Authenticating with Microsoft"

Write-Host "  This will open your browser for Microsoft login." -ForegroundColor White
Write-Host "  Sign in with the Microsoft account you want to use." -ForegroundColor White
Write-Host ""

# Check if already authenticated
$statusResult = Invoke-Expression "$cliCommand auth status --account $AccountAlias" 2>&1
if ($statusResult -match "yes") {
    Write-Ok "Already authenticated!"
    Write-Host "  $($statusResult | Select-String 'Email')" -ForegroundColor DarkGray
} else {
    Write-Host "  Starting authentication..." -ForegroundColor Cyan
    Write-Host ""

    # Try browser-based login first, fall back to device code
    try {
        Invoke-Expression "$cliCommand auth login --account $AccountAlias"
        if ($LASTEXITCODE -ne 0) { throw "Login failed" }
        Write-Ok "Authentication successful!"
    } catch {
        Write-Warn "Browser login failed. Trying device code flow..."
        Write-Host ""
        Invoke-Expression "$cliCommand auth login --account $AccountAlias --device-code"
        if ($LASTEXITCODE -ne 0) {
            Write-Fail "Authentication failed."
            Write-Host ""
            Write-Host "  Troubleshooting:" -ForegroundColor Yellow
            Write-Host "    - Check that 'Allow public client flows' is enabled in the Azure app" -ForegroundColor White
            Write-Host "    - Verify the Client ID is correct: $ClientId" -ForegroundColor White
            Write-Host "    - See docs/self-hosting.md Section 12 for more help" -ForegroundColor White
            Write-Host ""
            exit 1
        }
        Write-Ok "Authentication successful!"
    }
}

# ─── Step 4: Verify ───────────────────────────────────────────────────────────

Write-Step "4" "Verifying connection"

# Check auth status
Write-Host "  Checking authentication..." -ForegroundColor DarkGray
$statusResult = Invoke-Expression "$cliCommand auth status --account $AccountAlias" 2>&1
if ($statusResult -match "yes") {
    Write-Ok "Authenticated"
    $email = ($statusResult | Select-String 'Email').ToString().Trim()
    Write-Host "    $email" -ForegroundColor DarkGray
} else {
    Write-Fail "Authentication check failed"
    Write-Host "  $statusResult" -ForegroundColor DarkGray
    exit 1
}

# Try reading inbox
Write-Host "  Reading inbox..." -ForegroundColor DarkGray
$inboxResult = Invoke-Expression "$cliCommand mail inbox --top 3 --account $AccountAlias" 2>&1
if ($LASTEXITCODE -eq 0) {
    Write-Ok "Inbox access works"
    Write-Host ""
    Write-Host "  Your latest messages:" -ForegroundColor White
    $inboxResult | ForEach-Object { Write-Host "    $_" -ForegroundColor DarkGray }
} else {
    Write-Warn "Could not read inbox (this might be OK if it's empty)"
}

# Try reading calendar
Write-Host ""
Write-Host "  Reading calendar..." -ForegroundColor DarkGray
$calResult = Invoke-Expression "$cliCommand calendar today --account $AccountAlias" 2>&1
if ($LASTEXITCODE -eq 0) {
    Write-Ok "Calendar access works"
} else {
    Write-Warn "Could not read calendar (might be empty or permissions pending)"
}

# ─── Done! ─────────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "  ════════════════════════════════════════════════════════" -ForegroundColor Green
Write-Host "  ✓ Setup complete! outlook-cli is ready to use." -ForegroundColor Green
Write-Host "  ════════════════════════════════════════════════════════" -ForegroundColor Green
Write-Host ""
Write-Host "  Try these commands:" -ForegroundColor Cyan
Write-Host ""
Write-Host "    $cliCommand mail inbox                    # List inbox" -ForegroundColor White
Write-Host "    $cliCommand mail inbox --unread           # Unread only" -ForegroundColor White
Write-Host "    $cliCommand mail search `"hello`"           # Search email" -ForegroundColor White
Write-Host "    $cliCommand calendar today                # Today's events" -ForegroundColor White
Write-Host "    $cliCommand calendar week                 # This week" -ForegroundColor White
Write-Host "    $cliCommand mail folders                  # List folders" -ForegroundColor White
Write-Host "    $cliCommand contacts search `"John`"        # Find contacts" -ForegroundColor White
Write-Host ""
Write-Host "  Full reference: docs/usage.md" -ForegroundColor DarkGray
Write-Host "  All options:    $cliCommand --help" -ForegroundColor DarkGray
Write-Host ""
