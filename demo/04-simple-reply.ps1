<#
.SYNOPSIS
    Create a reply draft (safe — does NOT send the email).

.DESCRIPTION
    Demonstrates how to:
    - Create a reply draft with 'mail reply' using --body
    - Use --yes to skip the confirmation prompt (required for scripts)
    - Verify the draft was created by listing the Drafts folder

    SAFETY: This script creates a DRAFT only. It does not send anything. You can review and
    delete the draft in Outlook or with 'mail delete'.

    Prerequisites: Run 'outlook-cli mail inbox' first to populate short IDs.
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 0: List inbox to get short IDs
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 0: List Inbox ===" -ForegroundColor Cyan
Write-Host "We need short IDs from the inbox to know which message to reply to."

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --top 5" -ForegroundColor White
& $CLI mail inbox --top 5

# --------------------------------------------------------------------------------------------------
# Step 1: Create a reply draft
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Create a Reply Draft ===" -ForegroundColor Cyan
Write-Host @"
The 'mail reply' command creates a reply to the specified message. By
default it prompts for confirmation before sending. Here we create a
draft instead of sending.

The --body flag provides the reply text inline. For longer replies, you
can use --body-file to read from a file (see 05-template-reply.ps1).

The --yes flag skips the interactive confirmation prompt — required when
running in scripts or automation.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail reply 1 --body `"Thanks for the update!`" --yes" `
    -ForegroundColor White

# NOTE: Uncomment the line below to actually create the draft. This is safe — it creates a draft,
# not a sent message.
# & $CLI mail reply 1 --body "Thanks for the update!" --yes

Write-Host "`n(Command commented out for safety — uncomment to run)" `
    -ForegroundColor DarkYellow

# --------------------------------------------------------------------------------------------------
# Step 2: Verify the draft was created
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Check Drafts Folder ===" -ForegroundColor Cyan
Write-Host @"
After creating a reply draft, it appears in the Drafts folder. You can
list drafts to verify it was created, then review or delete it.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail inbox --folder Drafts --top 5" -ForegroundColor White
& $CLI mail inbox --folder Drafts --top 5

# --------------------------------------------------------------------------------------------------
# Step 3: Reply-all example
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Reply All ===" -ForegroundColor Cyan
Write-Host @"
Use --all to reply to all recipients (sender + To + CC). Without --all,
the reply goes only to the original sender.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI mail reply 1 --all --body `"Noted, thanks everyone.`" --yes" `
    -ForegroundColor White
Write-Host "(Not executed — shown for reference)" -ForegroundColor DarkYellow

# --------------------------------------------------------------------------------------------------
# Cleanup note
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Cleanup ===" -ForegroundColor Cyan
Write-Host @"
To delete a draft you created during this demo:
  $CLI mail inbox --folder Drafts --top 5   # Find the draft's short ID
  $CLI mail delete <id> --yes               # Delete it
"@

Write-Host "`n--- Done! Run 05-template-reply.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
