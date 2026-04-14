<#
.SYNOPSIS
    Registers an Azure App for outlook-cli with the correct Microsoft Graph permissions.

.DESCRIPTION
    Creates an app registration in Microsoft Entra ID (formerly Azure Active Directory)
    with all required delegated permissions for outlook-cli. Outputs the Client ID that
    users need to authenticate.

    This is a one-time setup. The resulting app registration can be shared by everyone
    in your organization — each person authenticates with their own Microsoft account.

.NOTES
    Requires: Az PowerShell module (will auto-install if missing)
    Cost: Free (Azure App Registrations are always free)
    Time: ~2 minutes

.EXAMPLE
    .\self-host-azure.ps1
    # Creates the app with default read/write permissions

.EXAMPLE
    .\self-host-azure.ps1 -AppName "my-outlook-tool"
    # Creates with a custom app name

.EXAMPLE
    .\self-host-azure.ps1 -IncludeSend -IncludeShared
    # Also adds Mail.Send and shared/delegate mailbox permissions
#>

param(
    [string]$AppName = "outlook-cli",

    # Add Mail.Send permission (allows sending email from own account)
    [switch]$IncludeSend,

    # Add shared/delegate mailbox permissions (read/write/send on behalf of others)
    [switch]$IncludeShared
)

# ─── Check for Az module ───────────────────────────────────────────────────────

if (-not (Get-Module -ListAvailable -Name Az.Resources)) {
    Write-Host ""
    Write-Host "  The Az PowerShell module is required but not installed." -ForegroundColor Yellow
    Write-Host "  Installing now (one-time setup, may take a minute)..." -ForegroundColor Yellow
    Write-Host ""
    Install-Module Az -Scope CurrentUser -Force -AllowClobber
}

# ─── Login to Azure ────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "  Opening browser for Azure login..." -ForegroundColor Cyan
Write-Host ""
Connect-AzAccount | Out-Null

# ─── Microsoft Graph Permission GUIDs ──────────────────────────────────────────
#
# These are the well-known GUIDs for Microsoft Graph delegated permissions.
# They are the same for every Azure tenant worldwide — Microsoft publishes them at:
# https://learn.microsoft.com/en-us/graph/permissions-reference
#
# You can also look up any permission GUID at:
# https://graphpermissions.merill.net/
#
# Resource API ID:
#   00000003-0000-0000-c000-000000000000  =  Microsoft Graph
#
# Permission Type:
#   "Scope" = Delegated permission (acts as the signed-in user)
#   "Role"  = Application permission (acts as the app itself — NOT used here)
#

$graphApiId = "00000003-0000-0000-c000-000000000000"  # Microsoft Graph API resource ID

# ── Core permissions (always included) ───────────────────────────────────────
$permissions = @(
    # GUID                                    Permission Name        What It Does
    # ────────────────────────────────────    ───────────────────    ──────────────────────────────────────────
    @{ Id = "e1fe6dd8-ba31-4d61-89e7-88639da4683d"; Type = "Scope" }  # User.Read          — Read signed-in user's profile (name, email, photo)
    @{ Id = "570282fd-fa5c-430d-a7fd-fc8dc98a9dca"; Type = "Scope" }  # Mail.Read          — Read the user's email messages
    @{ Id = "024d486e-b451-40bb-833d-3e66d98c5c73"; Type = "Scope" }  # Mail.ReadWrite     — Create drafts, move/flag/delete messages
    @{ Id = "465a38f9-76ea-45b9-9f34-9e8b0d4b0b42"; Type = "Scope" }  # Calendars.Read     — Read the user's calendar events
    @{ Id = "1ec239c2-d7c9-4623-a91a-a9775856bb36"; Type = "Scope" }  # Calendars.ReadWrite— Create, update, and delete calendar events
    @{ Id = "7ab1d382-f21e-4acd-a863-ba3e13f7da61"; Type = "Scope" }  # offline_access     — Maintain access (refresh tokens so user stays logged in)
)

# ── Shared/delegate mailbox permissions (optional) ───────────────────────────
if ($IncludeShared) {
    $permissions += @(
        # These let the user access OTHER people's mailboxes/calendars IF those
        # people have explicitly granted delegate access via Outlook settings.
        @{ Id = "e383f46e-2787-4529-855e-0681a7b0274b"; Type = "Scope" }  # Mail.Read.Shared      — Read another user's mailbox
        @{ Id = "5df07973-7d5d-46ed-9847-1271055cbd51"; Type = "Scope" }  # Mail.ReadWrite.Shared  — Create drafts in another user's mailbox
        @{ Id = "a367ab51-6b49-43bf-a36a-db3e02c856b0"; Type = "Scope" }  # Mail.Send.Shared      — Send on behalf of another user (shows "sent by X on behalf of Y")
        @{ Id = "2b9c4f44-29d4-4c3f-b7a1-ce59344cebec"; Type = "Scope" }  # Calendars.Read.Shared — Read another user's calendar
    )
}

# ── Direct send permission (optional) ────────────────────────────────────────
if ($IncludeSend) {
    $permissions += @(
        @{ Id = "e383f46e-2787-4529-855e-0681a7b0274b"; Type = "Scope" }  # Mail.Send             — Send email as the signed-in user (use with caution)
    )
    Write-Host ""
    Write-Host "  ⚠ Including Mail.Send permission." -ForegroundColor Yellow
    Write-Host "    Configure send_to whitelists in accounts.json to restrict" -ForegroundColor Yellow
    Write-Host "    which recipients each account can send to." -ForegroundColor Yellow
    Write-Host ""
}

# ── NEVER include these (dangerous application-level permissions) ────────────
#
# Mail.ReadWrite.All  (a40ea23a-...) — Reads ALL users' mail without consent
# Calendars.ReadWrite.All            — Reads ALL users' calendars without consent
# Mail.Send (as Application role)    — Sends as ANY user without their consent
#
# These are "Application" permissions (Type = "Role"), not "Delegated" (Type = "Scope").
# outlook-cli only uses delegated permissions, which require user sign-in and consent.

# ─── Create the App Registration ───────────────────────────────────────────────

Write-Host "  Creating app registration '$AppName'..." -ForegroundColor Cyan

try {
    $app = New-AzADApplication `
        -DisplayName $AppName `
        -SignInAudience "AzureADandPersonalMicrosoftAccount" `
        -SPARedirectUri @() `
        -PublicClientRedirectUri "http://localhost:53847/callback" `
        -IsFallbackPublicClient

    # Set the required Graph API permissions on the app manifest.
    # Users still need to consent on first login (or admin can pre-consent for the org).
    Update-AzADApplication -ObjectId $app.Id -RequiredResourceAccess @(
        @{
            ResourceAppId  = $graphApiId
            ResourceAccess = $permissions
        }
    ) -ErrorAction SilentlyContinue

} catch {
    Write-Host ""
    Write-Host "  ✗ Failed to create app registration:" -ForegroundColor Red
    Write-Host "    $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
    Write-Host "  Common fixes:" -ForegroundColor Yellow
    Write-Host "    - Make sure you have permission to create apps in your Azure tenant" -ForegroundColor White
    Write-Host "    - For personal accounts, try the portal walkthrough instead:" -ForegroundColor White
    Write-Host "      See docs/self-hosting.md Section 2, Option A" -ForegroundColor White
    Write-Host ""
    exit 1
}

# ─── Output results ────────────────────────────────────────────────────────────

$clientId = $app.AppId

Write-Host ""
Write-Host "  ════════════════════════════════════════════════════════" -ForegroundColor Green
Write-Host "  ✓ App registration created successfully!" -ForegroundColor Green
Write-Host "  ════════════════════════════════════════════════════════" -ForegroundColor Green
Write-Host ""
Write-Host "  App Name:   $AppName" -ForegroundColor White
Write-Host "  Client ID:  $clientId" -ForegroundColor Yellow
Write-Host ""
Write-Host "  ────────────────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host ""
Write-Host "  Save this Client ID! You'll need it for the next step." -ForegroundColor White
Write-Host ""
Write-Host "  Permissions configured:" -ForegroundColor Cyan
Write-Host "    ✓ User.Read            — Read user profile" -ForegroundColor White
Write-Host "    ✓ Mail.Read            — Read email" -ForegroundColor White
Write-Host "    ✓ Mail.ReadWrite       — Create drafts, organize email" -ForegroundColor White
Write-Host "    ✓ Calendars.Read       — Read calendar" -ForegroundColor White
Write-Host "    ✓ Calendars.ReadWrite  — Create/edit calendar events" -ForegroundColor White
Write-Host "    ✓ offline_access       — Stay logged in" -ForegroundColor White
if ($IncludeShared) {
    Write-Host "    ✓ Mail.Read.Shared     — Read delegate mailboxes" -ForegroundColor White
    Write-Host "    ✓ Mail.ReadWrite.Shared— Drafts in delegate mailboxes" -ForegroundColor White
    Write-Host "    ✓ Mail.Send.Shared     — Send on behalf of delegates" -ForegroundColor White
    Write-Host "    ✓ Calendars.Read.Shared— Read delegate calendars" -ForegroundColor White
}
if ($IncludeSend) {
    Write-Host "    ✓ Mail.Send            — Send email directly" -ForegroundColor Yellow
}
Write-Host ""
Write-Host "  Next step — set up your account:" -ForegroundColor Cyan
Write-Host ""
Write-Host "    .\self-host-client.ps1 -ClientId $clientId" -ForegroundColor White
Write-Host ""
