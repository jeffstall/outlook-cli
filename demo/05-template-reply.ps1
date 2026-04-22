<#
.SYNOPSIS
    Create a formatted email reply using a markdown template with variables.

.DESCRIPTION
    Demonstrates how to:
    - Create a markdown template file with {{variable}} placeholders
    - Use --body-file and --template-vars to generate a formatted HTML reply
    - Understand the markdown-to-HTML conversion and variable substitution

    The template feature lets you write email bodies in markdown with {{variable}} placeholders.
    When you use --template-vars, the CLI:
    1. Reads the markdown file
    2. Replaces {{variable}} placeholders with your values
    3. Converts the markdown to HTML
    4. Creates the reply with the rendered HTML body

    Prerequisites: Run 'outlook-cli mail inbox' first to populate short IDs.
#>

$ErrorActionPreference = 'Stop'
$CLI = "outlook-cli"

# --------------------------------------------------------------------------------------------------
# Step 1: Create a markdown template
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 1: Create a Markdown Template ===" -ForegroundColor Cyan
Write-Host @"
Templates are plain markdown files with {{variable}} placeholders.
Variables are replaced at send time using --template-vars.

Let's create a simple follow-up template:
"@

$templatePath = Join-Path $PSScriptRoot "temp-reply-template.md"

$templateContent = @"
# Re: {{topic}}

Hi {{name}},

Thanks for the discussion about **{{topic}}**. Here's a quick summary:

## Key Points

{{key_points}}

## Next Steps

- I'll follow up with the details by **{{deadline}}**
- Let me know if anything needs clarification

Best regards
"@

Set-Content -Path $templatePath -Value $templateContent -Encoding UTF8
Write-Host "`nTemplate created at: $templatePath" -ForegroundColor Gray
Write-Host ""
Write-Host "--- Template content ---" -ForegroundColor DarkGray
Write-Host $templateContent -ForegroundColor White
Write-Host "--- End template ---" -ForegroundColor DarkGray

# --------------------------------------------------------------------------------------------------
# Step 2: Use the template with variable substitution
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 2: Apply Template Variables ===" -ForegroundColor Cyan
Write-Host @"
The --template-vars flag takes a comma-separated list of key=value pairs.
Each {{key}} in the template is replaced with the corresponding value.

The --body-file flag points to the markdown template. When combined with
--template-vars, the CLI processes variables first, then converts the
final markdown to HTML for the email body.
"@

$vars = "name=Alice,topic=Q4 Planning,key_points=Budget approved and timeline confirmed,deadline=Friday"

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host @"
  $CLI mail reply 1 ``
    --body-file "$templatePath" ``
    --template-vars "$vars" ``
    --yes
"@ -ForegroundColor White

# NOTE: Uncomment to actually create the reply draft:
# & $CLI mail reply 1 `
#     --body-file $templatePath `
#     --template-vars $vars `
#     --yes

Write-Host "(Command commented out for safety — uncomment to run)" `
    -ForegroundColor DarkYellow

# --------------------------------------------------------------------------------------------------
# Step 3: Using pre-built templates
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 3: Pre-Built Templates ===" -ForegroundColor Cyan
Write-Host @"
The demo/templates/ directory includes ready-to-use templates:

  templates/meeting-followup.md  — Post-meeting summary with action items
  templates/weekly-update.md     — Weekly status report for teams

Example using the meeting follow-up template:
"@

$meetingTemplate = Join-Path $PSScriptRoot "templates" "meeting-followup.md"

Write-Host "`nCommand:" -ForegroundColor Yellow
Write-Host @"
  $CLI mail reply 1 ``
    --body-file "$meetingTemplate" ``
    --template-vars "topic=Sprint Review,name=Team,date=Monday,action_items=- Complete design doc,deadline=Friday,sender_name=Jeff" ``
    --yes
"@ -ForegroundColor White

# --------------------------------------------------------------------------------------------------
# Step 4: How markdown-to-HTML conversion works
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 4: How It Works Under the Hood ===" -ForegroundColor Cyan
Write-Host @"
The conversion pipeline:

  1. Read the .md file
  2. Replace all {{variable}} placeholders with --template-vars values
  3. Convert markdown to HTML (headings, bold, lists, links, etc.)
  4. Set the email body content type to HTML
  5. Create the reply/draft with the rendered HTML body

This means your recipients see a nicely formatted HTML email, even
though you authored it in plain markdown. Headings become <h1>/<h2>,
**bold** becomes <strong>, lists become <ul>/<li>, etc.

If a variable in the template has no matching value in --template-vars,
it remains as {{variable}} in the output (not replaced).
"@

# --------------------------------------------------------------------------------------------------
# Cleanup: Remove the temporary template
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Cleanup ===" -ForegroundColor Cyan
if (Test-Path $templatePath) {
    Remove-Item $templatePath -Force
    Write-Host "Removed temporary template: $templatePath" -ForegroundColor Gray
}

# --------------------------------------------------------------------------------------------------
# Step 5: Draft-and-send workflow
# --------------------------------------------------------------------------------------------------
Write-Host "`n=== Step 5: Draft and Send Workflow ===" -ForegroundColor Cyan
Write-Host @"
The 'mail draft' command now saves the created draft with index 1,
making it easy to review and send in a two-step workflow.

Use 'mail drafts' to list all drafts, or 'mail send 1' to send the
most recently created draft.

IMPORTANT: Use plain numbers like 'mail send 1'. Never use '#1'
because # starts a comment in PowerShell and silently breaks the command.
"@

Write-Host "`nCommands:" -ForegroundColor Yellow
Write-Host @"
  $CLI mail draft --to "bob@example.com" --subject "Follow-up" --body "Details here" --yes
  $CLI mail drafts                            # List drafts folder
  $CLI mail send 1 --yes                      # Send the draft by index
"@ -ForegroundColor White

Write-Host "(Commands not run for safety — uncomment to try)" `
    -ForegroundColor DarkYellow

Write-Host "`n--- Done! Run 06-calendar-today.ps1 next. ---" -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to exit"
