<#
.SYNOPSIS
    First-time setup for outlook-cli: login, create an account alias, and verify.

.DESCRIPTION
    This script walks through the initial setup steps for outlook-cli:
    1. Authenticate with Microsoft via OAuth2 (opens a browser)
    2. Register an account alias for convenient access
    3. Verify the account is configured and working

    You need an Azure app registration client ID before running this script. See docs/AZURE-SETUP.md
    for instructions on creating one.
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 1: Authenticate with Microsoft
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Authenticate with Microsoft ===" -ForegroundColor Cyan
Write-Host @"
The 'auth login' command starts an OAuth2 flow. It opens your browser to
Microsoft's login page. After you sign in and grant permissions, the CLI
stores encrypted tokens locally in ~/.outlook-cli/.

If you're on a headless server (SSH, container), add --device-code to get a
code you can enter at https://microsoft.com/devicelogin on any device.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI auth login --client-id <YOUR_CLIENT_ID>" -ForegroundColor White
Write-Host ""

# Uncomment and replace YOUR_CLIENT_ID to run:
# & $CLI auth login --client-id YOUR_CLIENT_ID

# --------------------------------------------------------------------------------------------------
# Step 2: Create an account alias
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Create an Account Alias ===" -ForegroundColor Cyan
Write-Host @"
Accounts let you manage multiple Microsoft accounts (personal, work, etc.).
Each account gets an alias — a short name you use with --account on any
command. The first account you add becomes the default.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI account add personal --client-id <YOUR_CLIENT_ID>" -ForegroundColor White
Write-Host ""
Write-Host "For a work/school account with a specific tenant:" -ForegroundColor Gray
Write-Host "  $CLI account add work --client-id <YOUR_CLIENT_ID> --tenant contoso.onmicrosoft.com" -ForegroundColor White
Write-Host ""

# Uncomment and replace YOUR_CLIENT_ID to run:
# & $CLI account add personal --client-id YOUR_CLIENT_ID

# After adding the account, authenticate it:
Write-Host "Then authenticate the new account:" -ForegroundColor Yellow
Write-Host "  $CLI auth login --account personal" -ForegroundColor White
Write-Host ""

# --------------------------------------------------------------------------------------------------
# Step 3: Verify the account works
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Verify Your Account ===" -ForegroundColor Cyan
Write-Host @"
The 'account list' command shows all configured accounts, their email
addresses, and which one is the default. This confirms everything is
set up correctly.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI account list" -ForegroundColor White
Write-Host ""

# Uncomment to run:
# & $CLI account list

Write-Host "`nExpected output:" -ForegroundColor Gray
Write-Host @"
  Accounts:
    personal (default) — you@outlook.com [common]
"@

# --------------------------------------------------------------------------------------------------
# Bonus: Check auth status
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Bonus: Check Auth Status ===" -ForegroundColor Cyan
Write-Host @"
You can verify token status at any time with 'auth status'. This shows
whether you have a valid token without making any Graph API calls.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI auth status" -ForegroundColor White
Write-Host "  $CLI auth status --json   # Machine-readable output" -ForegroundColor White

Write-Host "`n--- Setup complete! Run 02-list-inbox.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
