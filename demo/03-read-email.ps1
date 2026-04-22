<#
.SYNOPSIS
    Read emails with various display options.

.DESCRIPTION
    Demonstrates how to:
    - Read the latest email using short IDs from the last inbox listing
    - Read a specific email by its full Graph ID
    - Use --plain for plain-text rendering
    - Use --format json for structured output
    - Use --truncate for previewing long emails
    - Use --body-preview for a quick glance

    Prerequisites: Run 'outlook-cli mail inbox' first to populate short IDs.
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 0: List inbox to populate short IDs
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 0: Populate Short IDs ===" -ForegroundColor Cyan
Write-Host @"
Short IDs (1, 2, 3...) are assigned by 'mail inbox' or 'mail search'.
You must run one of these first — the IDs refer to the most recent listing.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --top 5" -ForegroundColor White
& $CLI mail inbox --top 5

# --------------------------------------------------------------------------------------------------
# Step 1: Read the latest email (short ID 1)
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Read the Latest Email ===" -ForegroundColor Cyan
Write-Host @"
Short ID '1' is always the most recent message from the last inbox listing.
This is the quickest way to read the latest email.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail read 1" -ForegroundColor White
& $CLI mail read 1

# --------------------------------------------------------------------------------------------------
# Step 2: Read by full Graph ID
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Read by Full Graph ID ===" -ForegroundColor Cyan
Write-Host @"
For scripts that need stable references, use the full Microsoft Graph
message ID. You can get it from JSON output of 'mail inbox' or 'mail read'.
"@

Write-Host "`nGetting the ID of the latest message:" -ForegroundColor Yellow
Write-Host "  `$id = ($CLI mail inbox --top 1 --format json | ConvertFrom-Json)[0].id" `
    -ForegroundColor White
Write-Host "  $CLI mail read `$id" -ForegroundColor White

$id = (& $CLI mail inbox --top 1 --format json | ConvertFrom-Json)[0].id
Write-Host "`nMessage ID: $id" -ForegroundColor Gray
& $CLI mail read $id

# --------------------------------------------------------------------------------------------------
# Step 3: Truncated preview
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Truncated Preview ===" -ForegroundColor Cyan
Write-Host @"
Long emails (newsletters, HTML-heavy messages) can flood the terminal.
Use --truncate to limit the body to a specific number of characters.
The CLI shows a notice with the full body length so you know what's cut.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail read 1 --truncate 200" -ForegroundColor White
& $CLI mail read 1 --truncate 200

# --------------------------------------------------------------------------------------------------
# Step 4: Body preview only
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 4: Body Preview ===" -ForegroundColor Cyan
Write-Host @"
The --body-preview flag shows only the ~255 character preview from the
Graph API. This is the fastest option — it doesn't fetch the full body.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail read 1 --body-preview" -ForegroundColor White
& $CLI mail read 1 --body-preview

# --------------------------------------------------------------------------------------------------
# Step 5: JSON output for scripting
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: JSON Output ===" -ForegroundColor Cyan
Write-Host @"
JSON output includes every field from the Graph API response — subject,
sender, recipients, body, timestamps, importance, attachments, and more.
Perfect for piping to jq, ConvertFrom-Json, or processing in scripts.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail read 1 --format json" -ForegroundColor White
& $CLI mail read 1 --format json

# --------------------------------------------------------------------------------------------------
# Step 6: Plain text rendering
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 6: Plain Text ===" -ForegroundColor Cyan
Write-Host @"
By default, 'mail read' shows the HTML body. Use --plain to request the
plain-text version from the Graph API. Note: not all messages have a
plain-text body — Graph may return an empty body for HTML-only messages.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail read 1 --plain" -ForegroundColor White
& $CLI mail read 1 --plain

Write-Host "`n--- Done! Run 04-simple-reply.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
