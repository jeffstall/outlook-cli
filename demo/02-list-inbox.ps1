<#
.SYNOPSIS
    List your inbox in different formats and explore folder options.

.DESCRIPTION
    Demonstrates how to:
    - List inbox messages in text (default), JSON, and markdown formats
    - Limit results with --top
    - List other mail folders (Sent Items, Drafts, etc.)
    - Extract unread count from JSON output for scripting
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 1: Basic inbox listing (text format)
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Basic Inbox Listing ===" -ForegroundColor Cyan
Write-Host @"
The default format is a text table showing sender, subject, and date.
Each message gets a short numeric ID (1, 2, 3...) that you can use in
subsequent commands like 'mail read 1' or 'mail reply 2'.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox" -ForegroundColor White
& $CLI mail inbox

# --------------------------------------------------------------------------------------------------
# Step 2: Limit results with --top
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Limit Results ===" -ForegroundColor Cyan
Write-Host "Use --top to control how many messages are returned." -ForegroundColor Gray
Write-Host "This is useful for quick checks or when piping to other tools."

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --top 5" -ForegroundColor White
& $CLI mail inbox --top 5

# --------------------------------------------------------------------------------------------------
# Step 3: JSON format for scripting
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: JSON Format ===" -ForegroundColor Cyan
Write-Host @"
JSON output includes all fields from the Graph API response. This is
ideal for scripting — pipe to jq, ConvertFrom-Json, or your own tools.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --top 3 --format json" -ForegroundColor White
& $CLI mail inbox --top 3 --format json

# --------------------------------------------------------------------------------------------------
# Step 4: Markdown format
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 4: Markdown Format ===" -ForegroundColor Cyan
Write-Host "Markdown output is useful for documentation or rendering in tools" `
    "that support markdown." -ForegroundColor Gray

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --top 3 --format markdown" -ForegroundColor White
& $CLI mail inbox --top 3 --format markdown

# --------------------------------------------------------------------------------------------------
# Step 5: List other folders
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: Other Folders ===" -ForegroundColor Cyan
Write-Host @"
Use --folder to list messages from any mail folder. Common folder names:
  Inbox, Sent Items, Drafts, Archive, Deleted Items, Junk Email
You can also use custom folder names that you've created in Outlook.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --folder `"Sent Items`" --top 5" -ForegroundColor White
& $CLI mail inbox --folder "Sent Items" --top 5

# --------------------------------------------------------------------------------------------------
# Step 6: Unread count (scripting example)
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 6: Unread Count (Scripting) ===" -ForegroundColor Cyan
Write-Host @"
Combine --unread with JSON output and PowerShell to count unread messages.
This pattern is useful for monitoring scripts or dashboard integrations.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  `$msgs = $CLI mail inbox --unread --format json | ConvertFrom-Json" `
    -ForegroundColor White
Write-Host "  Write-Host `"Unread messages: `$(`$msgs.Count)`"" -ForegroundColor White

$msgs = & $CLI mail inbox --unread --format json | ConvertFrom-Json
Write-Host "`nUnread messages: $($msgs.Count)" -ForegroundColor Green

Write-Host "`n--- Done! Run 03-read-email.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
