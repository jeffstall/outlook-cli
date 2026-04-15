# Outlook Skill — NanoClaw

Access Microsoft Outlook email, calendar, and contacts from NanoClaw agent containers.

## Quick Start

```bash
# One-line setup inside a NanoClaw container:
./skill/nanoclaw/setup.sh --client-id YOUR_CLIENT_ID --bin /opt/outlook-cli/bin/outlook-cli.js

# Start the email channel (webhook-based, near-instant):
./skill/nanoclaw/gateway.sh --bin /opt/outlook-cli/bin/outlook-cli.js
```

## Security

- **Configurable permissions.** Scope restrictions per account via `accounts.json`. Read-only accounts prevent all write operations.
- **PII redaction.** Use `--redact` to strip sensitive data before the agent sees email content.
- **All write operations use `--yes --json`** to skip interactive prompts.
- Token cache is AES-256-GCM encrypted. Set `OUTLOOK_CLI_PASSPHRASE` for consistent encryption across container restarts.

## Channel Integration

NanoClaw agents need near-instant email delivery. The `gateway.sh` script automatically:

1. Starts outlook-cli in **webhook mode** (push notifications from Microsoft Graph, ~1–5 second latency)
2. Outputs JSONL events to stdout for NanoClaw to consume as a channel
3. Falls back to **fast-poll mode** (5-second adaptive polling) if no tunnel tool is installed
4. Handles subscription renewal, reconciliation, and graceful shutdown

**No manual watcher configuration, job files, or cron setup needed.**

### NanoClaw Container Configuration

```yaml
# NanoClaw container config
volumes:
  - ~/.outlook-cli:/root/.outlook-cli    # Persist tokens across restarts

environment:
  OUTLOOK_CLI_CLIENT_ID: "your-client-id"
  OUTLOOK_CLI_PASSPHRASE: "your-secure-passphrase"

channels:
  - name: outlook
    type: process
    command: /opt/outlook-cli/skill/nanoclaw/gateway.sh
    format: jsonl
```

### Container Setup (Dockerfile or setupCommand)

```dockerfile
# Option 1: Node.js runtime (install from npm or copy files)
COPY outlook-cli/ /opt/outlook-cli/
RUN cd /opt/outlook-cli && npm install --production

# Option 2: Native binary (no runtime needed, ~10 MB)
COPY publish/linux-x64/outlook-cli /usr/local/bin/outlook-cli
```

Or in setupCommand:

```bash
# Copy just the binary (no git clone needed):
cp /shared/outlook-cli /usr/local/bin/outlook-cli
chmod +x /usr/local/bin/outlook-cli
```

### Initial Authentication

Since containers typically don't have a browser, use device code flow:

```bash
outlook-cli auth login --device-code --client-id YOUR_CLIENT_ID
```

Go to [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin) on any device, enter the code, and sign in. After this one-time setup, tokens refresh automatically.

### Environment Variables

| Variable | Purpose | Required |
|---|---|---|
| `OUTLOOK_CLI_CLIENT_ID` | Azure app client ID | Yes (or configure via `account add`) |
| `OUTLOOK_CLI_PASSPHRASE` | Token cache encryption passphrase | Recommended |
| `OUTLOOK_CLI_BIN` | Path to outlook-cli binary | No (auto-detected) |

## CLAUDE.md Integration

Add to your agent's `CLAUDE.md`:

```markdown
## Outlook Access

You have access to `outlook-cli` for reading and managing Outlook email and calendar.

Commands (always use --json for structured output, --yes to skip prompts):
- `outlook-cli mail inbox --json` — List inbox
- `outlook-cli mail inbox --json --redact` — List inbox with PII redacted
- `outlook-cli mail read MESSAGE_ID --json --plain` — Read a message
- `outlook-cli mail read MESSAGE_ID --json --redact` — Read with PII redacted
- `outlook-cli mail read MESSAGE_ID --json --attachments` — Read with attachment list
- `outlook-cli mail attachments MESSAGE_ID --json` — List attachment metadata
- `outlook-cli mail search "query" --json` — Search messages
- `outlook-cli mail draft --to "addr" --subject "subj" --body "text" --yes --json` — Create draft
- `outlook-cli mail draft --to "addr" --subject "subj" --body "text" --attach file.pdf --yes --json` — Draft with attachment
- `outlook-cli mail reply MESSAGE_ID --body "text" --yes --json` — Reply
- `outlook-cli calendar today --json` — Today's events
- `outlook-cli contacts search "name" --json` — Find contacts

Permissions are configurable per account. Read-only accounts can only read mail and calendar.
```

## Available Commands

### Email — Read

```bash
outlook-cli mail inbox --json
outlook-cli mail inbox --unread --json
outlook-cli mail inbox --top 50 --json                           # Pagination
outlook-cli mail inbox --page next --json                        # Auto-paginate
outlook-cli mail inbox --json --redact                           # PII-safe
outlook-cli mail read MESSAGE_ID --json --plain
outlook-cli mail read MESSAGE_ID --json --attachments            # With attachment list
outlook-cli mail read MESSAGE_ID --json --redact                 # PII-safe
outlook-cli mail search "search query" --json
outlook-cli mail folders --json
outlook-cli mail attachments MESSAGE_ID --json                   # List attachments
outlook-cli mail download-attachment MSG_ID ATT_ID --output-dir ./downloads
```

### Email — Write

```bash
outlook-cli mail draft --to "recipient@example.com" --subject "Subject" --body "Body" --yes --json
outlook-cli mail draft --to "..." --subject "..." --body "..." --attach file.pdf --yes --json
outlook-cli mail reply MESSAGE_ID --body "Reply text" --yes --json
outlook-cli mail forward MESSAGE_ID --to "recipient@example.com" --yes --json
outlook-cli mail send MESSAGE_ID --yes --json
outlook-cli mail move MESSAGE_ID --folder "Archive" --yes --json
outlook-cli mail delete MESSAGE_ID --yes --json
outlook-cli mail flag MESSAGE_ID --json
outlook-cli mail mark-read MESSAGE_ID --json
```

### Calendar

```bash
outlook-cli calendar today --json
outlook-cli calendar week --json
outlook-cli calendar view EVENT_ID --json
outlook-cli calendar create --subject "Meeting" --start "2026-01-15T14:00:00" --end "2026-01-15T15:00:00" --yes --json
```

### Contacts

```bash
outlook-cli contacts search "John" --json
```

## OneCLI Agent Vault Integration

If using NanoClaw's credential proxy (OneCLI Agent Vault), configure it to inject `OUTLOOK_CLI_CLIENT_ID` and `OUTLOOK_CLI_PASSPHRASE` at request time. This keeps credentials out of the container filesystem.
