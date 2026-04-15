---
name: outlook
description: Read and manage Microsoft Outlook email, calendar, and contacts via Graph API. Read-only by default; write operations create drafts only. Cannot send email (Mail.Send is permanently excluded).
metadata: {"openclaw": {"requires": {"bins": ["outlook-cli"]}, "os": ["darwin", "linux", "win32"]}}
---

# Outlook Skill — OpenClaw

Access Microsoft Outlook email, calendar, and contacts. This skill wraps the `outlook-cli` command-line tool.

## Quick Start

```powershell
# Windows — one-line setup:
.\skill\openclaw\setup.ps1 -ClientId YOUR_CLIENT_ID -OutlookCliBin "C:\tools\outlook-cli.exe"

# Start the email gateway (webhook-based, near-instant):
.\skill\openclaw\gateway.ps1 -OutlookCliBin "C:\tools\outlook-cli.exe"
```

```bash
# Linux/macOS — one-line setup:
./skill/openclaw/setup.sh --client-id YOUR_CLIENT_ID --bin /usr/local/bin/outlook-cli

# Start the email gateway:
./skill/openclaw/gateway.sh --bin /usr/local/bin/outlook-cli
```

## Security

- **Cannot send email.** The Azure app registration excludes `Mail.Send`. Draft creation is the maximum write capability.
- **All write operations use `--yes --json`** to skip interactive prompts when invoked by the agent.
- **Multi-account:** Use `--account <alias>` to target specific accounts.

## Gateway Integration

OpenClaw gateways expect near-instant message delivery. The `gateway.ps1` / `gateway.sh` scripts automatically:

1. Start outlook-cli in **webhook mode** (push notifications from Microsoft Graph)
2. Pipe JSONL events to the OpenClaw gateway endpoint
3. Handle tunnel setup (cloudflared), subscription management, and auto-renewal
4. Fall back to fast-poll mode if no tunnel tool is available

**No manual watcher or job configuration is needed.**

### OpenClaw Configuration

```yaml
# In your OpenClaw agent configuration
channels:
  - name: outlook-email
    type: process
    command: outlook-cli watch --mode webhook --jsonl --no-calendar
    format: jsonl

skills:
  - name: outlook
    type: cli
    binary: outlook-cli
    description: "Read and manage Microsoft Outlook email and calendar"
```

### Environment Variables

| Variable | Purpose | Required |
|---|---|---|
| `OUTLOOK_CLI_CLIENT_ID` | Azure app client ID | Yes (or pass via `--client-id`) |
| `OUTLOOK_CLI_PASSPHRASE` | Token cache encryption passphrase | Recommended in containers |
| `OUTLOOK_CLI_BIN` | Path to outlook-cli binary | No (defaults to `outlook-cli` on PATH) |
| `OPENCLAW_GATEWAY_URL` | Gateway webhook endpoint | No (defaults to `http://localhost:8080/incoming`) |

## Available Commands

### Email — Read

```bash
outlook-cli mail inbox --json
outlook-cli mail inbox --unread --json
outlook-cli mail read MESSAGE_ID --json --plain
outlook-cli mail search "search query" --json
outlook-cli mail folders --json
```

### Email — Write (creates drafts, never sends)

```bash
outlook-cli mail draft --to "recipient@example.com" --subject "Subject" --body "Body" --yes --json
outlook-cli mail reply MESSAGE_ID --body "Reply text" --yes --json
outlook-cli mail reply MESSAGE_ID --body "Reply text" --all --yes --json
outlook-cli mail forward MESSAGE_ID --to "recipient@example.com" --comment "FYI" --yes --json
outlook-cli mail move MESSAGE_ID --folder "Archive" --yes --json
outlook-cli mail flag MESSAGE_ID --json
outlook-cli mail mark-read MESSAGE_ID --json
```

### Calendar

```bash
outlook-cli calendar today --json
outlook-cli calendar week --json
outlook-cli calendar range --start "2026-01-15" --end "2026-01-16" --json
outlook-cli calendar view EVENT_ID --json
outlook-cli calendar list-calendars --json
outlook-cli calendar create --subject "Meeting" --start "2026-01-15T14:00:00" --end "2026-01-15T15:00:00" --yes --json
```

### Contacts

```bash
outlook-cli contacts search "John" --json
```

### Account Management

```bash
outlook-cli account list --json
outlook-cli auth status --json
```

## Output Format

All commands support `--json` for structured JSON output. Without `--json`, output is human-readable tables.

## Multi-Account

```bash
outlook-cli mail inbox --account work --json
outlook-cli mail inbox --account personal --json
```
