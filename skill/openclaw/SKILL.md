---
name: outlook
description: Read and manage Microsoft Outlook email, calendar, and contacts via Graph API. Supports attachments, PII redaction, pagination, and multi-account delegate access.
metadata: {"openclaw": {"requires": {"bins": ["outlook-cli"]}, "os": ["darwin", "linux", "win32"]}}
---

# Outlook Skill — OpenClaw

Access Microsoft Outlook email, calendar, and contacts. This skill wraps the `outlook-cli` command-line tool, providing the agent with full email management capabilities including attachments, PII-safe content, and large mailbox pagination.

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

- **Configurable permissions:** Scope restrictions per account via `accounts.json`. Read-only accounts cannot send, draft, or modify messages.
- **PII redaction:** Use `--redact` to strip email addresses, phone numbers, credit cards, SSNs, and API keys before passing content to the agent. See [PII Redaction](#pii-redaction-for-agent-safety).
- **Multi-account isolation:** Use `--account <alias>` to target specific accounts. Each account has independent token caches and permission scopes.
- **Forbidden scope:** `Mail.ReadWrite.All` (application-level access to all mailboxes) is permanently blocked.
- **All write operations use `--yes --json`** to skip interactive prompts when invoked by the agent.

## Recommended Two-Account Pattern

For agent deployments, configure two accounts:

1. **Primary account (read-only):** Monitor the user's inbox for messages addressed to the agent.
2. **Agent account (read-write):** Send responses, create drafts, manage calendar.

```bash
# Setup
outlook-cli auth login --account primary --mode read-only   # User's mailbox
outlook-cli auth login --account agent                       # Agent's mailbox

# Agent reads user's inbox
outlook-cli mail inbox --account primary --json --redact

# Agent responds from its own account
outlook-cli mail draft --account agent --to "user@example.com" --subject "Re: Request" --body "Done" --yes --json
```

This ensures the agent cannot modify the user's mailbox, only read it.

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
outlook-cli mail inbox --json                                   # Latest 25 messages
outlook-cli mail inbox --unread --json                           # Unread only
outlook-cli mail inbox --top 50 --json                           # First 50
outlook-cli mail inbox --top 25 --skip 25 --json                 # Page 2
outlook-cli mail inbox --page next --json                        # Next page (auto)
outlook-cli mail inbox --redact --json                           # PII-safe output
outlook-cli mail read MESSAGE_ID --json --plain                  # Full message
outlook-cli mail read MESSAGE_ID --json --redact                 # PII-safe full message
outlook-cli mail read MESSAGE_ID --json --attachments            # Include attachment list
outlook-cli mail read MESSAGE_ID --json --body-preview           # Preview only (~255 chars)
outlook-cli mail read MESSAGE_ID --json --truncate 1000          # First 1000 chars
outlook-cli mail search "search query" --json                    # KQL search
outlook-cli mail search "search query" --json --redact           # PII-safe search
outlook-cli mail folders --json                                  # List all folders
```

### Email — Attachments

```bash
outlook-cli mail attachments MESSAGE_ID --json                   # List attachments
outlook-cli mail download-attachment MSG_ID ATT_ID --output-dir ./downloads  # Download
outlook-cli mail draft --to "..." --subject "..." --body "..." --attach report.pdf --yes --json
```

### Email — Write

```bash
outlook-cli mail draft --to "recipient@example.com" --subject "Subject" --body "Body" --yes --json
outlook-cli mail draft --to "a@x.com,b@x.com" --cc "c@x.com" --subject "..." --body "..." --yes --json
outlook-cli mail reply MESSAGE_ID --body "Reply text" --yes --json
outlook-cli mail reply MESSAGE_ID --body "Reply text" --all --yes --json
outlook-cli mail forward MESSAGE_ID --to "recipient@example.com" --comment "FYI" --yes --json
outlook-cli mail send MESSAGE_ID --yes --json                    # Send a draft
outlook-cli mail move MESSAGE_ID --folder "Archive" --yes --json
outlook-cli mail delete MESSAGE_ID --yes --json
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

### Diagnostics

```bash
outlook-cli doctor                       # Health check
outlook-cli telemetry summary            # API performance stats
outlook-cli log summary                  # Recent operations
outlook-cli log show CORRELATION_ID      # Specific operation detail
```

## PII Redaction for Agent Safety

When the `--redact` flag is used, outlook-cli replaces PII with tokenized placeholders:

| PII Type | Token Format | Example |
|----------|-------------|---------|
| Email address | `**REDACTED-N:email**` | alice@corp.com → **REDACTED-1:email** |
| Phone number | `**REDACTED-N:phone**` | 555-123-4567 → **REDACTED-2:phone** |
| Credit card | `**REDACTED-N:cc**` | 4111...1111 → **REDACTED-3:cc** |
| SSN | `**REDACTED-N:ssn**` | 123-45-6789 → **REDACTED-4:ssn** |
| IP address | `**REDACTED-N:ip**` | 192.168.1.1 → **REDACTED-5:ip** |
| API key | `**REDACTED-N:key**` | ghp_ABC... → **REDACTED-6:key** |

In JSON output, `_redactionMapping` contains the token→original mapping for reconstruction.

**Agent round-trip:** The agent can reference tokens in its response (e.g., "Send email to **REDACTED-1:email**"), and the CLI can reconstruct the original values before executing the operation.

## Output Format

All commands support `--json` for structured JSON output (recommended for agent use). Without `--json`, output is human-readable tables.

Additional formats: `--format markdown`, `--format html`.

## Pagination

Large mailboxes are paginated automatically. Use `--top N` and `--skip N` for manual control, or `--page next` / `--page prev` for automatic cursor-based navigation.

## Multi-Account

```bash
outlook-cli mail inbox --account work --json
outlook-cli mail inbox --account personal --json
outlook-cli mail read MSG_ID --as delegate@example.com --json  # Delegate access
```
