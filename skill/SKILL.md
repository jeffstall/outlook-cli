---
name: outlook
description: Read and manage Microsoft Outlook email, calendar, and contacts via Graph API. Read-only by default; write operations create drafts only. Cannot send email (Mail.Send is permanently excluded).
metadata: {"openclaw": {"requires": {"bins": ["outlook-cli"]}, "os": ["darwin", "linux", "win32"]}}
---

# Outlook Skill

Access Microsoft Outlook email, calendar, and contacts. This skill wraps the `outlook-cli` command-line tool.

## Security

- **Cannot send email.** The Azure app registration excludes Mail.Send. Draft creation is the maximum write capability.
- **All write operations use `--yes --json`** to skip interactive prompts when invoked by the agent.
- **Multi-account:** Use `--account <alias>` to target specific accounts.

## Setup

1. Install `outlook-cli`: `git clone` + `npm install` + `npm link` (or `node bin/outlook-cli.js` directly)
2. Register an Azure app: see `docs/AZURE-SETUP.md` in the outlook-cli repo
3. Authenticate: `outlook-cli auth login --device-code`

## Available Commands

### Email — Read

```bash
# List inbox (default 25 messages)
outlook-cli mail inbox --json

# List unread only
outlook-cli mail inbox --unread --json

# Read a specific message
outlook-cli mail read MESSAGE_ID --json --plain

# Search messages
outlook-cli mail search "search query" --json

# List mail folders
outlook-cli mail folders --json
```

### Email — Write (creates drafts, never sends)

```bash
# Create a draft
outlook-cli mail draft --to "recipient@example.com" --subject "Subject" --body "Body text" --yes --json

# Create a reply draft
outlook-cli mail reply MESSAGE_ID --body "Reply text" --yes --json

# Create a reply-all draft
outlook-cli mail reply MESSAGE_ID --body "Reply text" --all --yes --json

# Forward a message (creates draft)
outlook-cli mail forward MESSAGE_ID --to "recipient@example.com" --comment "FYI" --yes --json

# Move a message to a folder
outlook-cli mail move MESSAGE_ID --folder "Archive" --yes --json

# Flag/unflag a message
outlook-cli mail flag MESSAGE_ID --json
outlook-cli mail flag MESSAGE_ID --unflag --json

# Mark read/unread
outlook-cli mail mark-read MESSAGE_ID --json
outlook-cli mail mark-read MESSAGE_ID --unread --json
```

### Calendar

```bash
# Today's events
outlook-cli calendar today --json

# This week's events
outlook-cli calendar week --json

# Events in a date range
outlook-cli calendar range --start "2026-01-15T00:00:00" --end "2026-01-16T00:00:00" --json

# View a specific event
outlook-cli calendar view EVENT_ID --json

# List all calendars
outlook-cli calendar list-calendars --json

# Create an event
outlook-cli calendar create --subject "Meeting" --start "2026-01-15T14:00:00" --end "2026-01-15T15:00:00" --attendees "person@example.com" --yes --json
```

### Contacts

```bash
# Search contacts and GAL
outlook-cli contacts search "John" --json
```

### Account Management

```bash
# List configured accounts
outlook-cli account list --json

# Check auth status
outlook-cli auth status --json
```

## Output Format

All commands support `--json` for structured JSON output. Without `--json`, output is human-readable tables.

## Multi-Account

Use `--account <alias>` with any command to target a specific account:

```bash
outlook-cli mail inbox --account work --json
outlook-cli mail inbox --account personal --json
```
