<#
.SYNOPSIS
    Set up a watch rule that monitors inbox for emails from a specific sender.

.DESCRIPTION
    Demonstrates how to:
    - Create a multi-job watch configuration file
    - Configure rules with conditions and actions
    - Start and stop the watcher
    - Understand the watch config format

    This script sets up a watcher that monitors for emails from your boss (or any specific
    sender), flags them, moves them to a "Boss" folder, and logs an alert.

    Watch mode uses Microsoft Graph delta queries — an efficient pull-based approach. Each poll
    only transfers messages that changed since the last check, so it's lightweight even for
    large mailboxes.
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 1: Understand the watch config
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Watch Configuration ===" -ForegroundColor Cyan
Write-Host @"
Watch mode can run multiple jobs, each with its own account, folder,
polling interval, and rules. The configuration is a JSON file with a
'jobs' array. Let's look at boss-watcher-config.json:
"@

$configPath = Join-Path $PSScriptRoot "boss-watcher-config.json"

Write-Host "`nConfig file: $configPath" -ForegroundColor Gray
Write-Host ""
Get-Content $configPath | Write-Host

# --------------------------------------------------------------------------------------------------
# Step 2: Explain each config field
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Config Fields Explained ===" -ForegroundColor Cyan
Write-Host @"
Each job in the 'jobs' array has these fields:

  name      — A unique identifier for this watch job
  account   — Which outlook-cli account to use (alias from 'account list')
  folder    — Mail folder to watch (default: Inbox)
  interval  — Polling interval in seconds (minimum 30 for poll mode)
  mode      — Watch mode: "poll" (default), "fast-poll", or "webhook"

  rules     — Array of condition/action pairs:
    condition — Match criteria:
      from        — Sender email (supports * wildcards)
      subject     — Subject text match
      importance  — "high", "normal", or "low"
      isRead      — true or false

    actions   — What to do when a rule matches:
      "flag"          — Flag the message for follow-up
      "mark-read"     — Mark the message as read
      { "move": "X" } — Move to folder X (must exist in Outlook)
      { "run": "cmd" } — Execute a shell command
                         Supports variable substitution:
                         `${subject}, `${from}, `${id}
"@ -ForegroundColor White

# --------------------------------------------------------------------------------------------------
# Step 3: Customize the config
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Customize for Your Setup ===" -ForegroundColor Cyan
Write-Host @"
Before running, you should:

  1. Edit boss-watcher-config.json:
     - Change "from": "*@company.com" to your boss's email
     - Change "account": "default" to your account alias
     - Change "move": "Boss" to an existing folder in Outlook
       (or create a "Boss" folder in Outlook first)

  2. Make sure you're authenticated:
     $CLI auth status

  3. Optionally validate the config without starting:
     $CLI watch --config boss-watcher-config.json --validate
"@

# --------------------------------------------------------------------------------------------------
# Step 4: How to start the watcher
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 4: Start the Watcher ===" -ForegroundColor Cyan
Write-Host @"
Start the watcher with --config pointing to your JSON file. The watcher
runs in the foreground and prints events as they occur.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI watch --config `"$configPath`"" -ForegroundColor White
Write-Host ""
Write-Host "What happens:" -ForegroundColor Gray
Write-Host @"
  1. Initial sync — fetches all existing messages to establish a baseline
     (no rules are triggered for existing messages)
  2. Incremental polling — every 30 seconds, checks for new/changed messages
  3. Rule evaluation — when a new message matches a condition, actions execute
  4. Delta tokens — sync state is saved, surviving restarts

  Press Ctrl+C to stop the watcher gracefully.
"@

# NOTE: Uncomment to actually start the watcher:
# & $CLI watch --config $configPath

Write-Host "(Command commented out — uncomment in the script to run)" `
    -ForegroundColor DarkYellow

# --------------------------------------------------------------------------------------------------
# Step 5: Alternative — simple single-account watch
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: Simple Watch (No Config File) ===" -ForegroundColor Cyan
Write-Host @"
For simpler monitoring without rules, you can watch directly from the
command line — no config file needed:
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI watch --account default" -ForegroundColor White
Write-Host ""
Write-Host "With JSONL output for piping to another tool:" -ForegroundColor Gray
Write-Host "  $CLI watch --jsonl --account default | my-processor.ps1" `
    -ForegroundColor White
Write-Host ""
Write-Host "Fast-poll mode for quicker response (5-60 second adaptive):" -ForegroundColor Gray
Write-Host "  $CLI watch --mode fast-poll --interval 15" -ForegroundColor White

# --------------------------------------------------------------------------------------------------
# Step 6: Stopping the watcher
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 6: Stopping ===" -ForegroundColor Cyan
Write-Host @"
Press Ctrl+C in the terminal where the watcher is running. It will:
  1. Complete any in-progress delta query
  2. Save delta tokens to disk (for seamless restart)
  3. Exit cleanly

To reset the watch state (force a full re-sync on next start):
  Remove-Item ~\.outlook-cli\delta-*.json
"@

Write-Host "`n--- Done! You've completed all demo scripts. ---" -ForegroundColor Green
Write-Host "See WALKTHROUGH.md for a comprehensive tutorial." -ForegroundColor Gray
Write-Host ""
Read-Host "Press Enter to exit"
