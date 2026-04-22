# Outlook Skill — NanoClaw

Access Microsoft Outlook email, calendar, contacts, and OneDrive files from NanoClaw agent containers via the `outlook-cli` command-line tool.

## Important Rules

1. **Always use `--json --yes`** for all commands. `--json` gives structured output; `--yes` skips confirmation prompts.
2. **Never fabricate message/event IDs.** Always get IDs from a list or search command first.
3. **Use `--latest-reply` when reading replies** to strip quoted thread content and save tokens.
4. **Use `--body-preview` or `--truncate` for triage** — only `mail read` the full body when needed.
5. **Use `--redact` when PII is not needed** for the task.

## Setup

```bash
# Linux/macOS container:
./skill/nanoclaw/setup.sh --client-id YOUR_CLIENT_ID --bin /opt/outlook-cli/bin/outlook-cli.js
```

```powershell
# Windows:
.\skill\nanoclaw\setup.ps1 -ClientId YOUR_CLIENT_ID -OutlookCliBin "C:\tools\outlook-cli.exe"
```

Since containers typically don't have a browser, both setup scripts use device code flow. Go to [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin) on any device, enter the code, and sign in. Tokens refresh automatically after this one-time setup.

## Security

- **Configurable permissions.** Scope restrictions per account via `accounts.json`. Read-only accounts prevent all write operations.
- **PII redaction.** `--redact` replaces emails, phones, SSNs, credit cards, API keys with `**REDACTED-N:type**` tokens. JSON output includes `_redactionMapping` for round-trip reconstruction.
- **Forbidden scope.** `Mail.ReadWrite.All` is permanently blocked.
- Token cache is AES-256-GCM encrypted. **Set `OUTLOOK_CLI_PASSPHRASE`** for consistent encryption across container restarts.

## Channel (Gateway)

The gateway scripts emit JSONL events to stdout. Calendar events are included by default.

```yaml
# NanoClaw container config
channels:
  - name: outlook
    type: process
    command: /opt/outlook-cli/skill/nanoclaw/gateway.sh
    format: jsonl
```

```bash
# Start the channel:
./skill/nanoclaw/gateway.sh --bin /opt/outlook-cli/bin/outlook-cli.js

# Email only (no calendar events):
./skill/nanoclaw/gateway.sh --bin /opt/outlook-cli/bin/outlook-cli.js --no-calendar
```

## Container Configuration

```yaml
volumes:
  - ~/.outlook-cli:/root/.outlook-cli    # Persist tokens across restarts

environment:
  OUTLOOK_CLI_CLIENT_ID: "your-client-id"
  OUTLOOK_CLI_PASSPHRASE: "your-secure-passphrase"
```

### Container Setup (Dockerfile)

```dockerfile
# Option 1: Native binary (no runtime needed, ~10 MB)
COPY publish/linux-x64/outlook-cli /usr/local/bin/outlook-cli

# Option 2: Node.js runtime
COPY outlook-cli/ /opt/outlook-cli/
RUN cd /opt/outlook-cli && npm install --production
```

## Environment Variables

| Variable | Purpose | Required |
|---|---|---|
| `OUTLOOK_CLI_CLIENT_ID` | Azure app client ID | Yes |
| `OUTLOOK_CLI_PASSPHRASE` | Token cache encryption passphrase | Recommended |
| `OUTLOOK_CLI_BIN` | Path to outlook-cli binary | No (auto-detected) |

---

## Email — Read

```bash
outlook-cli mail inbox --json                                   # Latest 25 messages
outlook-cli mail inbox --unread --json                           # Unread only
outlook-cli mail inbox --top 50 --json                           # First 50
outlook-cli mail inbox --top 25 --skip 25 --json                 # Page 2
outlook-cli mail inbox --page next --json                        # Next page (auto)
outlook-cli mail inbox --redact --json                           # PII-safe output
outlook-cli mail read MSG_ID --json --plain                      # Full message (plain text)
outlook-cli mail read MSG_ID --json --latest-reply               # Latest reply only (stripped chain)
outlook-cli mail read MSG_ID --json --body-preview               # Preview only (~255 chars)
outlook-cli mail read MSG_ID --json --truncate 1000              # First 1000 chars of body
outlook-cli mail read MSG_ID --json --attachments                # Include attachment list
outlook-cli mail read MSG_ID --json --redact                     # PII-safe full message
outlook-cli mail search "search query" --json                    # KQL search
outlook-cli mail folders --json                                  # List all folders
outlook-cli mail drafts --json                                   # List drafts folder
```

### Token-Efficient Reading Strategy

1. **Triage:** `mail inbox --json` — scan subjects and senders
2. **Preview:** `mail read MSG_ID --json --body-preview` — ~255 char preview
3. **Latest reply:** `mail read MSG_ID --json --latest-reply` — just the newest reply
4. **Full read:** `mail read MSG_ID --json --plain` — complete body (only when needed)

## Email — Attachments

```bash
outlook-cli mail attachments MSG_ID --json                       # List attachments
outlook-cli mail download-attachment MSG_ID ATT_ID --output-dir ./downloads
outlook-cli mail draft --to "..." --subject "..." --body "..." --attach file.pdf --yes --json
```

## Email — Drafts

```bash
outlook-cli mail drafts --json                                   # List all drafts
outlook-cli mail draft --to "a@x.com" --subject "Hi" --body "..." --yes --json  # Create draft
outlook-cli mail send 1 --yes --json                             # Send draft by short index
```

The `mail draft` command saves the new draft with index `1` and prints a send hint. Use
`mail drafts` to list all drafts, then `mail send <index>` to send one.

## Email — Write

```bash
outlook-cli mail draft --to "a@x.com" --subject "Subject" --body "Body" --yes --json
outlook-cli mail draft --to "a@x.com,b@x.com" --cc "c@x.com" --subject "..." --body "..." --yes --json
outlook-cli mail reply MSG_ID --body "Reply text" --yes --json
outlook-cli mail reply MSG_ID --body "Reply text" --all --yes --json
outlook-cli mail forward MSG_ID --to "a@x.com" --comment "FYI" --yes --json
outlook-cli mail send MSG_ID --yes --json                        # Send a saved draft
outlook-cli mail move MSG_ID --folder "Archive" --yes --json
outlook-cli mail delete MSG_ID --yes --json
outlook-cli mail flag MSG_ID --json
outlook-cli mail mark-read MSG_ID --json
```

## Calendar — Read

```bash
outlook-cli calendar today --json                                # Today's events
outlook-cli calendar week --json                                 # This week's events
outlook-cli calendar range --start "2026-01-15" --end "2026-01-16" --json
outlook-cli calendar view EVENT_ID --json                        # Event details
outlook-cli calendar list-calendars --json                       # All calendars
```

### Short Indexes for Calendar Events

`calendar today`, `calendar week`, and `calendar range` save event indexes to
`~/.outlook-cli/last-results.json`. Use short indexes instead of long Graph IDs:

```bash
outlook-cli calendar today --json                                # Lists events with indexes
outlook-cli calendar view 1 --json                               # View first event by index
outlook-cli calendar view 2 --json                               # View second event
outlook-cli calendar delete 3 --yes --json                       # Delete third event by index
```

Indexes are account-aware — `last-results.json` stores the `accountAlias` and `type`.
When you use a short index, the stored account is automatically applied if no `--account`
flag is given.

**IMPORTANT (PowerShell):** Always use plain numbers like `calendar view 1`. Never use
`#1` because `#` starts a comment in PowerShell and silently breaks the command.

## Calendar — Write

```bash
outlook-cli calendar create --subject "Meeting" --start "2026-01-15T14:00:00" --end "2026-01-15T15:00:00" --yes --json
outlook-cli calendar create --subject "Lunch" --start "..." --end "..." --location "Cafe" --attendees "a@x.com,b@x.com" --yes --json
outlook-cli calendar delete EVENT_ID --yes --json
outlook-cli calendar delete 1 --yes --json                       # Delete by short index
```

## OneDrive

```bash
outlook-cli drive list --json                                    # Root folder contents
outlook-cli drive list "/Documents" --json                       # Specific folder
outlook-cli drive list --top 100 --json                          # More items
outlook-cli drive search "quarterly report" --json               # Search files
outlook-cli drive upload ./report.pdf "/Reports/Q1.pdf"          # Upload file (<4MB)
outlook-cli drive download ITEM_ID --output-dir ./downloads      # Download file
outlook-cli drive mkdir "New Folder" "/Documents"                # Create folder
outlook-cli drive share ITEM_ID --type view --scope organization # Sharing link
```

**Note:** OneDrive requires `Files.Read` (read ops) or `Files.ReadWrite` (write ops) scopes configured in the Azure app.

## Contacts

```bash
outlook-cli contacts search "John" --json                        # Search contacts
```

## Multi-Account & Delegate Access

```bash
outlook-cli mail inbox --account work --json                     # Specific account
outlook-cli mail read MSG_ID --as delegate@example.com --json    # Delegate access
outlook-cli account list --json                                  # List all accounts
outlook-cli auth status --json                                   # Check auth status
```

## Diagnostics

```bash
outlook-cli doctor                                               # Health check
outlook-cli telemetry summary                                    # API performance
outlook-cli log summary                                          # Recent operations
```

## Pagination

Use `--top N` and `--skip N` for manual control, or `--page next` / `--page prev` for automatic cursor-based navigation.

## Email — Templates

Write email in markdown with `{{variables}}`, auto-converted to professional HTML:

```bash
# Create a markdown template file, then use it as the body
outlook-cli mail draft --to "a@x.com" --subject "Follow-up" \
  --body-file template.md \
  --template-vars "name=Alice,topic=Q3 Planning,date=2026-04-21" \
  --yes --json

# Reply using a template (variables are substituted, markdown → HTML)
outlook-cli mail reply MSG_ID \
  --body-file reply-template.md \
  --template-vars "action_items=Review budget,deadline=Friday" \
  --yes --json

# Forward with a template comment
outlook-cli mail forward MSG_ID --to "team@x.com" \
  --body-file forward-note.md \
  --template-vars "context=See attached report" \
  --yes --json
```

**Template format:** Standard markdown with `{{variableName}}` placeholders:

```markdown
# Meeting Follow-up: {{topic}}

Hi {{name}},

Thank you for the discussion about **{{topic}}** on {{date}}.

## Action Items

{{action_items}}

Please review by **{{deadline}}** and reply with questions.
```

**How it works:**
- `.md` files are auto-detected — no need to set `--body-content-type HTML`
- Variables from `--template-vars` replace `{{placeholders}}` before conversion
- Markdown is converted to email-safe HTML with inline styles
- Unreferenced `{{variables}}` are left as-is (not stripped, not errored)
- Variable values are HTML-escaped to prevent injection

## Workflow Patterns

### Read and Summarize Inbox

```bash
outlook-cli mail inbox --unread --json                           # Get unread messages
outlook-cli mail read MSG_ID --json --latest-reply --plain       # Read each one efficiently
```

### Review Today's Calendar with Short Indexes

```bash
outlook-cli calendar today --json                                # List events (saves indexes)
outlook-cli calendar view 1 --json                               # View first event details
outlook-cli calendar view 2 --json                               # View second event details
outlook-cli calendar delete 3 --yes --json                       # Cancel third event
```

### Draft and Send Email

```bash
outlook-cli mail draft --to "a@x.com" --subject "Update" --body "Here's the update." --yes --json
outlook-cli mail send 1 --yes --json                             # Send the draft by index
```

### Real-Time Watcher: Auto-Sort Emails from Important Senders

Use `outlook-cli watch` to monitor the inbox in real time and react to new emails as they arrive. This example sorts emails from a specific sender into a dedicated folder:

```bash
# Step 1: Start the watcher in JSONL mode (outputs one JSON event per line)
outlook-cli watch --mode fast-poll --jsonl --json

# Step 2: For each incoming mail.changed event, the agent should:
# 2a. Read the latest reply (not the entire thread) to determine the sender
outlook-cli mail read MSG_ID --json --latest-reply

# 2b. Check if it's from the target sender (e.g., boss@company.org)
# 2c. If yes, check if the target folder exists
outlook-cli mail folders --json

# 2d. If the folder exists, move the email into it:
outlook-cli mail move MSG_ID "From boss" --json --yes
```

**How watcher JSONL events work:**
- Each line on stdout is a self-contained JSON object: `{"type":"mail.changed","timestamp":"...","data":{...}}`
- Event types: `mail.changed` (new/modified), `mail.removed` (deleted), `calendar.changed`, `calendar.removed`, `heartbeat`
- The `data` field contains the message/event summary (subject, from, receivedDateTime)
- Use `--latest-reply` when reading the full message to save tokens

### Watcher: Read and Respond to Urgent Emails

```bash
# Start watching for new mail
outlook-cli watch --mode fast-poll --jsonl --json

# When a mail.changed event arrives with high importance:
outlook-cli mail read MSG_ID --json --latest-reply --plain       # Read only the latest reply
# Analyze the content, then draft a response:
outlook-cli mail reply MSG_ID --body "Acknowledged, working on it." --yes --json
```

### Watcher: Calendar Change Notifications

```bash
# Watch both mail AND calendar (default — calendar is included)
outlook-cli watch --mode fast-poll --jsonl --json

# When a calendar.changed event arrives:
outlook-cli calendar view EVENT_ID --json                        # Get full event details
# React to new meeting invites, cancellations, or time changes
```

### Monitor, Extract Attachments, Upload to OneDrive

```bash
outlook-cli mail inbox --unread --json                           # Check for new mail
outlook-cli mail attachments MSG_ID --json                       # List attachments
outlook-cli mail download-attachment MSG_ID ATT_ID --output-dir /tmp
outlook-cli drive upload /tmp/report.pdf "/Inbox Attachments/"   # Upload to OneDrive
outlook-cli mail mark-read MSG_ID --json                         # Mark as processed
```

## Scheduled Task Patterns

NanoClaw's task scheduler can automate periodic outlook-cli operations.

### Daily Inbox Summary (cron)

```yaml
tasks:
  - name: inbox-digest
    schedule: "0 9 * * *"    # Every day at 9 AM
    script: |
      UNREAD=$(outlook-cli mail inbox --unread --json --account nanoclaw | jq '.length')
      if [ "$UNREAD" -gt 0 ]; then
        echo "You have $UNREAD unread messages"
        exit 0  # Wake agent
      fi
      exit 1    # No new mail, don't wake
```

### Email Monitor (interval)

```yaml
tasks:
  - name: email-watch
    schedule:
      interval: "5m"
    script: |
      outlook-cli mail inbox --unread --json --account nanoclaw | jq -e 'length > 0'
```

### Calendar Reminder (one-time)

```yaml
tasks:
  - name: meeting-prep
    schedule: "2026-01-15T13:30:00"
    context: full
    script: |
      outlook-cli calendar today --json --account nanoclaw
```

## CLAUDE.md Template

Add to your group's `CLAUDE.md`:

```markdown
## Outlook Access

You have access to `outlook-cli` for reading and managing Outlook email, calendar, and OneDrive files.

**Always use `--json --yes`** for all commands. Never fabricate IDs — get them from list/search first.

Key commands:
- `outlook-cli mail inbox --json` — List inbox messages
- `outlook-cli mail read MSG_ID --json --latest-reply` — Read latest reply only
- `outlook-cli mail draft --to "addr" --subject "..." --body "..." --yes --json` — Draft
- `outlook-cli mail reply MSG_ID --body "..." --yes --json` — Reply
- `outlook-cli calendar today --json` — Today's events
- `outlook-cli calendar create --subject "..." --start "..." --end "..." --yes --json` — Create event
- `outlook-cli drive list --json` — List OneDrive files
- `outlook-cli drive upload ./file "/Remote/path"` — Upload file
- `outlook-cli contacts search "name" --json` — Find contacts

Use `--redact` when PII is not needed. Use `--body-preview` for triage, `--latest-reply` for thread replies.
```

## Container Volume Mounts

Token persistence requires mounting `~/.outlook-cli/` from the host or a persistent volume:

```yaml
volumes:
  - ~/.outlook-cli:/root/.outlook-cli
```

Without this mount, the agent must re-authenticate after every container restart.

## Credential Proxy Integration

If using NanoClaw's credential proxy (Agent Vault), configure it to inject `OUTLOOK_CLI_CLIENT_ID` and `OUTLOOK_CLI_PASSPHRASE` at request time. This keeps credentials out of the container filesystem.

## Error Handling

| Error | Meaning | What to Do |
|-------|---------|------------|
| "Run `outlook-cli auth login`" | Token expired or missing | Re-authenticate with device code |
| 404 / "item not found" | Message/event was deleted or moved | Re-query the list |
| 429 / "rate limited" | Too many API calls | Wait and retry (CLI auto-retries) |
| "Write operation not allowed" | Account is read-only | Use a read-write account |
| "File exceeds 4MB" | Upload too large | Split file or use Graph API directly |
