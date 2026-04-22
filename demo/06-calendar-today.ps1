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
# Step 5: View event details
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: View Event Details ===" -ForegroundColor Cyan
Write-Host @"
To see full details of a specific event (attendees, body, recurrence),
use 'calendar view' with the event's Graph ID.

Get the ID from JSON output:
  `$eventId = ($CLI calendar today --format json | ConvertFrom-Json)[0].id
  $CLI calendar view `$eventId
"@

Write-Host "`nAttempting to get the first event ID..." -ForegroundColor Gray
try {
    $events = & $CLI calendar today --format json | ConvertFrom-Json
    if ($events -and $events.Count -gt 0) {
        $eventId = $events[0].id
        Write-Host "Event ID: $eventId" -ForegroundColor Gray
        Write-Host "`nCommand:" -ForegroundColor Yellow
        Write-Host "  $CLI calendar view $eventId" -ForegroundColor White
        & $CLI calendar view $eventId
    } else {
        Write-Host "No events today — skipping detail view." -ForegroundColor DarkYellow
        Write-Host "Try: $CLI calendar week --format json  to find an event ID" `
            -ForegroundColor Gray
    }
} catch {
    Write-Host "Could not retrieve events: $_" -ForegroundColor DarkYellow
    Write-Host "This is expected if you have no events today." -ForegroundColor Gray
}

# --------------------------------------------------------------------------------------------------
# Step 6: Markdown format
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 6: Markdown Format ===" -ForegroundColor Cyan
Write-Host "Markdown output is useful for embedding in docs or chat messages."

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host "  $CLI calendar today --format markdown" -ForegroundColor White
& $CLI calendar today --format markdown

Write-Host "`n--- Done! Run 07-boss-watcher.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
