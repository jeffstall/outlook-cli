# outlook-cli Walkthrough

A step-by-step tutorial covering email, calendar, and automation with `outlook-cli`. Each section
references a demo script you can run interactively.

---

## Getting Started

### Prerequisites

- **Node.js 20+** — download from [nodejs.org](https://nodejs.org/)
- **Azure app registration** — follow [docs/AZURE-SETUP.md](../docs/AZURE-SETUP.md) to create
  a client ID (takes ~5 minutes in the Azure portal)
- **Install dependencies:**
  ```bash
  cd outlook-cli
  npm install
  ```

### First Login

Authenticate with your Microsoft account:

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID
```

This opens your browser for OAuth2 authentication. After signing in, tokens are encrypted and
stored locally in `~/.outlook-cli/`. You won't need to log in again for 90 days (refresh tokens
renew silently).

For headless environments (SSH, containers):

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code
```

### Setting Up Accounts

Create a named alias for your account:

```bash
outlook-cli account add personal --client-id YOUR_CLIENT_ID
outlook-cli auth login --account personal
outlook-cli account list   # Verify
```

You can manage multiple accounts (personal, work, shared mailboxes) — each gets its own alias,
tokens, and configuration. See [docs/MULTI-ACCOUNT.md](../docs/MULTI-ACCOUNT.md).

> **Demo script:** [`01-setup-account.ps1`](01-setup-account.ps1)

---

## Your First Commands

### Listing Your Inbox

```bash
outlook-cli mail inbox              # Default text table
outlook-cli mail inbox --top 10     # Limit to 10 messages
outlook-cli mail inbox --unread     # Only unread messages
outlook-cli mail inbox --format json    # JSON for scripting
```

Each message gets a **short ID** (1, 2, 3...) that you use in subsequent commands. Short IDs are
valid until the next `mail inbox` or `mail search` call.

To list other folders:

```bash
outlook-cli mail inbox --folder "Sent Items"
outlook-cli mail inbox --folder Drafts
outlook-cli mail folders   # See all available folders with unread counts
```

> **Demo script:** [`02-list-inbox.ps1`](02-list-inbox.ps1)

### Reading Email

Read the latest email (short ID 1 from the most recent inbox listing):

```bash
outlook-cli mail read 1             # Full email with headers
outlook-cli mail read 1 --plain     # Plain text body
outlook-cli mail read 1 --truncate 200   # Preview (200 chars)
outlook-cli mail read 1 --body-preview   # ~255 char Graph API preview
outlook-cli mail read 1 --format json    # Full structured output
```

For scripts that need stable references, use the full Graph ID:

```bash
# Get the ID from JSON output
ID=$(outlook-cli mail inbox --top 1 --format json | jq -r '.[0].id')
outlook-cli mail read "$ID"
```

> **Demo script:** [`03-read-email.ps1`](03-read-email.ps1)

---

## Composing Email

### Simple Reply

Reply to a message using its short ID:

```bash
outlook-cli mail reply 1 --body "Thanks for the update!" --yes
outlook-cli mail reply 1 --all --body "Noted, thanks everyone." --yes
```

The `--yes` flag skips the confirmation prompt — required for scripts and automation.

To create a draft without sending:

```bash
outlook-cli mail draft \
  --to "bob@example.com" \
  --subject "Hello" \
  --body "Hi Bob!" \
  --yes
```

The `mail draft` command saves the new draft with index `1` and prints a send hint. Use
`mail drafts` to list all drafts, or `mail send 1` to send the draft by index:

```bash
outlook-cli mail drafts                           # List all drafts
outlook-cli mail send 1 --yes                     # Send the most recent draft
```

> **Demo script:** [`04-simple-reply.ps1`](04-simple-reply.ps1)

### Template Replies

For formatted emails, write the body in markdown with `{{variable}}` placeholders:

```markdown
# Re: {{topic}}

Hi {{name}},

Thanks for the discussion about **{{topic}}**.

## Next Steps
- Follow up by **{{deadline}}**
```

Then apply the template with variable substitution:

```bash
outlook-cli mail reply 1 \
  --body-file template.md \
  --template-vars "name=Alice,topic=Q4 Planning,deadline=Friday" \
  --yes
```

The CLI replaces variables, converts markdown to HTML, and creates the reply with a nicely
formatted body. The `demo/templates/` directory has ready-to-use templates:

- `meeting-followup.md` — Post-meeting summary with action items
- `weekly-update.md` — Weekly status report

> **Demo script:** [`05-template-reply.ps1`](05-template-reply.ps1)

---

## Calendar

### Viewing Events

```bash
outlook-cli calendar today                        # Today's events
outlook-cli calendar week                         # This week (Mon–Sun)
outlook-cli calendar range --start 2026-01-15 --end 2026-01-22   # Custom range
```

### Short Indexes

`calendar today`, `calendar week`, and `calendar range` save event indexes to
`~/.outlook-cli/last-results.json`. Use short indexes instead of long Graph IDs:

```bash
outlook-cli calendar today                        # Lists events with indexes 1, 2, 3...
outlook-cli calendar view 1                       # View first event by index
outlook-cli calendar view 2                       # View second event
outlook-cli calendar delete 3 --yes               # Delete third event by index
```

Indexes are account-aware — `last-results.json` stores the `accountAlias` and `type`, so
the correct account is used automatically when no `--account` flag is given.

**IMPORTANT:** Always use plain numbers like `calendar view 1`. Never use `#1` — the `#`
character starts a comment in PowerShell and silently breaks the command.

### Event Details

View details using a short index or the full Graph ID:

```bash
outlook-cli calendar view 1                       # By short index (preferred)
outlook-cli calendar view "$EVENT_ID"             # By full Graph ID
```

The detail view shows subject, time, location, organizer, attendees, and the event body.

### Output Formats

```bash
outlook-cli calendar today --format json       # Structured JSON
outlook-cli calendar today --format markdown   # Markdown table
```

> **Demo script:** [`06-calendar-today.ps1`](06-calendar-today.ps1)

---

## Automation

### Watch Mode

Watch mode monitors your mailbox for changes using Microsoft Graph delta queries. Three modes are
available:

| Mode | Latency | Best For |
|---|---|---|
| `poll` (default) | 30–60s | General monitoring |
| `fast-poll` | 5–60s adaptive | Quick response without external deps |
| `webhook` | ~1–5s push | Real-time gateway integration |

Simple watch (no config file):

```bash
outlook-cli watch --account default
outlook-cli watch --mode fast-poll --interval 15
outlook-cli watch --jsonl | my-processor.sh   # JSONL for piping
```

### Rule-Based Watch (Config File)

For automated actions, create a JSON config with conditions and actions:

```json
{
  "jobs": [
    {
      "name": "boss-emails",
      "account": "default",
      "folder": "Inbox",
      "interval": 30,
      "mode": "poll",
      "rules": [
        {
          "condition": { "from": "boss@company.com" },
          "actions": ["flag", { "move": "Boss" }]
        }
      ]
    }
  ]
}
```

Available actions: `flag`, `mark-read`, `{ "move": "FolderName" }`, `{ "run": "command ${subject}" }`.

Start the watcher:

```bash
outlook-cli watch --config watches.json
outlook-cli watch --config watches.json --validate   # Validate without running
```

Press `Ctrl+C` to stop. Delta tokens are saved to disk — the watcher picks up where it left off on
restart.

> **Demo script:** [`07-boss-watcher.ps1`](07-boss-watcher.ps1)
> **Config file:** [`boss-watcher-config.json`](boss-watcher-config.json)

---

## Tips & Tricks

### JSON Format for Scripting

Every command supports `--format json` (or `--json` shorthand). This is the key to scripting with
`outlook-cli`:

```powershell
# Count unread messages
$msgs = outlook-cli mail inbox --unread --json | ConvertFrom-Json
Write-Host "Unread: $($msgs.Count)"

# Get the subject of the latest email
$subject = (outlook-cli mail inbox --top 1 --json | ConvertFrom-Json)[0].subject

# List today's meeting locations
outlook-cli calendar today --json | jq '.[].location.displayName'
```

### Automation with `--yes`

All write commands prompt for confirmation by default. Use `--yes` to skip the prompt in scripts:

```bash
outlook-cli mail reply 1 --body "Acknowledged" --yes
outlook-cli mail move 1 --folder Archive --yes
outlook-cli mail flag 1 --yes
outlook-cli calendar create --subject "Lunch" --start "2026-01-20T12:00" --end "2026-01-20T13:00" --yes
```

### Delegate Access with `--as`

Access another user's mailbox (requires Exchange delegate permissions):

```bash
outlook-cli mail inbox --as shared-mailbox@company.com
outlook-cli calendar today --as colleague@company.com
outlook-cli mail read 1 --as shared-mailbox@company.com
```

This uses the `/users/{email}` Graph API path instead of `/me`. The account must have delegate or
shared mailbox access configured in Exchange/Entra ID.

### Useful Command Patterns

```bash
# Quick unread check
outlook-cli mail inbox --unread --top 5

# Search and read in one flow
outlook-cli mail search "from:alice subject:report"
outlook-cli mail read 1   # Reads the first search result

# Pagination for large mailboxes
outlook-cli mail inbox --top 50
outlook-cli mail inbox --page next
outlook-cli mail inbox --page next

# Export today's calendar as JSON
outlook-cli calendar today --json > today-events.json

# Review calendar and drill into details by index
outlook-cli calendar today
outlook-cli calendar view 1
outlook-cli calendar view 2

# Draft, review, and send
outlook-cli mail draft --to "team@x.com" --subject "Status" --body "All clear." --yes
outlook-cli mail drafts
outlook-cli mail send 1 --yes
```
