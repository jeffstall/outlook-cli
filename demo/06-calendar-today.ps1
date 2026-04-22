<#
.SYNOPSIS
    View calendar events: today, date ranges, event details, and formats.

.DESCRIPTION
    Demonstrates how to:
    - List today's calendar events with 'calendar today'
    - List events for a specific date range with 'calendar range'
    - View full details for a specific event
    - Use different output formats (text, JSON, markdown)
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 1: Today's events
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Today's Calendar ===" -ForegroundColor Cyan
Write-Host @"
The 'calendar today' command shows today's events in chronological order.
It uses the calendarView API, which expands recurring events into
individual occurrences (so your weekly standup shows up every day).
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar today" -ForegroundColor White
& $CLI calendar today

# --------------------------------------------------------------------------------------------------
# Step 2: This week's events
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: This Week's Events ===" -ForegroundColor Cyan
Write-Host "The 'calendar week' command shows Monday through Sunday of the" `
    "current week, grouped by day."

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar week" -ForegroundColor White
& $CLI calendar week

# --------------------------------------------------------------------------------------------------
# Step 3: Custom date range
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Custom Date Range ===" -ForegroundColor Cyan
Write-Host @"
Use 'calendar range' to query a specific time window. Both --start and
--end are required, in ISO 8601 format (YYYY-MM-DD or full datetime).
"@

# Calculate next Monday and the following Friday for the example
$nextMonday = (Get-Date).AddDays(((8 - [int](Get-Date).DayOfWeek) % 7))
$nextFriday = $nextMonday.AddDays(4)
$startDate = $nextMonday.ToString("yyyy-MM-dd")
$endDate = $nextFriday.ToString("yyyy-MM-dd")

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar range --start $startDate --end $endDate" -ForegroundColor White
& $CLI calendar range --start $startDate --end $endDate

# --------------------------------------------------------------------------------------------------
# Step 4: JSON output for scripting
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 4: JSON Output ===" -ForegroundColor Cyan
Write-Host @"
JSON format includes all Graph API fields: ID, subject, start/end times,
location, organizer, attendees, and more. Useful for scripting or
feeding into other tools.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar today --format json" -ForegroundColor White
& $CLI calendar today --format json

# --------------------------------------------------------------------------------------------------
# Step 5: View event details using short indexes
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: View Event Details (Short Indexes) ===" -ForegroundColor Cyan
Write-Host @"
After running 'calendar today', 'calendar week', or 'calendar range',
event indexes are saved to ~/.outlook-cli/last-results.json. You can
reference events by short index instead of their long Graph IDs.

IMPORTANT: Use plain numbers like 'calendar view 1'. Never use '#1'
because # starts a comment in PowerShell and silently breaks the command.
"@

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar view 1" -ForegroundColor White

try {
    $events = & $CLI calendar today --format json | ConvertFrom-Json
    if ($events -and $events.Count -gt 0) {
        # Short indexes are saved automatically — use index 1 for the first event
        Write-Host "`nViewing first event by short index..." -ForegroundColor Gray
        & $CLI calendar view 1
    } else {
        Write-Host "No events today — skipping detail view." -ForegroundColor DarkYellow
        Write-Host "Try: $CLI calendar week  to find events with indexes" `
            -ForegroundColor Gray
    }
} catch {
    Write-Host "Could not retrieve events: $_" -ForegroundColor DarkYellow
    Write-Host "This is expected if you have no events today." -ForegroundColor Gray
}

# --------------------------------------------------------------------------------------------------
# Step 6: Delete an event by short index
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 6: Delete by Short Index ===" -ForegroundColor Cyan
Write-Host @"
You can also delete events by short index. The index is account-aware:
last-results.json stores the accountAlias and type, so the correct
account is used automatically when no --account flag is given.

Example (not run — would delete the event):
  $CLI calendar delete 1 --yes
"@

# --------------------------------------------------------------------------------------------------
# Step 7: Markdown format
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 7: Markdown Format ===" -ForegroundColor Cyan
Write-Host "Markdown output is useful for embedding in docs or chat messages."

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar today --format markdown" -ForegroundColor White
& $CLI calendar today --format markdown

Write-Host "`n--- Done! Run 07-boss-watcher.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
