# outlook-cli

Cross-platform CLI for Microsoft Outlook — email, calendar, and contacts via the Microsoft Graph API.

**Key features:**
- 📧 Read inbox, search, create drafts, send on behalf of delegates
- 📅 View calendar events, create meetings
- 👥 Search contacts, manage aliases (`fred` → `freddie@outlook.com`)
- 🔐 AES-256-GCM encrypted token storage
- 👤 Multi-account support (personal + work accounts)
- 👥 Delegate access — read and send on behalf of other users (`--as fred`)
- 🖥️ Works on Mac, Linux, and Windows
- 📱 Device code flow for headless VMs (no browser needed)
- 🤖 `--json` output for AI agent consumption (OpenClaw, NanoClaw)
- 👀 Watch mode — real-time event monitoring via delta queries (`--jsonl` for agents)
- 🚫 **Cannot send from own account** — `Mail.Send` is permanently excluded; only delegate send-on-behalf-of is allowed

## Quick Start

```bash
# Clone and install dependencies
git clone https://github.com/jeffstall/outlook-cli.git
cd outlook-cli
npm install

# Option A: Create a global symlink for development (recommended)
npm link          # now "outlook-cli" works anywhere
# npm unlink -g outlook-cli   # to remove later

# Option B: Run directly without installing globally
node bin/outlook-cli.js --help

# Set up Azure app (one-time) — see docs/AZURE-SETUP.md
# Then authenticate:
outlook-cli auth login --client-id YOUR_CLIENT_ID

# On a headless VM:
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code

# Use it:
outlook-cli mail inbox
outlook-cli mail read MESSAGE_ID
outlook-cli mail search "from:bob subject:meeting"
outlook-cli calendar today
outlook-cli contacts search "Alice"
```

## Installation

```bash
# Development (from cloned repo)
npm install
npm link

# Production (when published to npm)
# npm install -g outlook-cli
```

Requires Node.js 20+.

## Azure App Registration (Microsoft Entra ID)

You need a free App Registration in Microsoft Entra ID to authenticate. See the [detailed setup guide](docs/AZURE-SETUP.md) for step-by-step instructions.

**Quick summary:**
1. Go to [entra.microsoft.com](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) → App registrations → New registration
2. Platform: "Mobile and desktop applications"
3. Redirect URI: `http://localhost:53847/callback`
4. Enable "Allow public client flows"
5. Add permissions: `User.Read`, `Mail.Read`, `Mail.ReadWrite`, `Mail.Read.Shared`, `Mail.ReadWrite.Shared`, `Mail.Send.Shared`, `Calendars.Read`, `Calendars.ReadWrite`, `Calendars.Read.Shared`, `offline_access`
6. ⚠️ Do **NOT** add `Mail.Send` (delegate send-on-behalf-of via `Mail.Send.Shared` is fine)

## Usage

### Authentication

```bash
# Interactive login (opens browser)
outlook-cli auth login --client-id YOUR_CLIENT_ID

# Device code login (for headless VMs)
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code

# Check status
outlook-cli auth status

# Logout
outlook-cli auth logout
```

### Email

```bash
# List inbox
outlook-cli mail inbox
outlook-cli mail inbox --top 10 --unread

# Read a message
outlook-cli mail read MESSAGE_ID
outlook-cli mail read MESSAGE_ID --plain

# Search
outlook-cli mail search "quarterly report"

# List folders
outlook-cli mail folders

# Create a draft (not sent!)
outlook-cli mail draft --to "bob@example.com" --subject "Hello" --body "Hi Bob"
outlook-cli mail draft --to "bob@example.com" --subject "Report" --body-file report.html

# Reply / Reply All
outlook-cli mail reply MESSAGE_ID --body "Thanks!"
outlook-cli mail reply MESSAGE_ID --body-file reply.html --all

# Forward (creates draft)
outlook-cli mail forward MESSAGE_ID --to "carol@example.com"
outlook-cli mail forward MESSAGE_ID --to "carol@example.com" --body-file notes.txt

# Move message
outlook-cli mail move MESSAGE_ID --folder Archive

# Flag / Mark read
outlook-cli mail flag MESSAGE_ID
outlook-cli mail mark-read MESSAGE_ID
```

### Calendar

```bash
# Today's events
outlook-cli calendar today

# This week
outlook-cli calendar week

# Date range
outlook-cli calendar range --start 2026-01-15 --end 2026-01-22

# View event details
outlook-cli calendar view EVENT_ID

# List calendars
outlook-cli calendar list-calendars

# Create event
outlook-cli calendar create \
  --subject "Team Standup" \
  --start "2026-01-15T09:00:00" \
  --end "2026-01-15T09:30:00" \
  --attendees "alice@example.com,bob@example.com" \
  --location "Conference Room A"
```

### Contacts & Aliases

```bash
# Search contacts and GAL
outlook-cli contacts search "Alice Johnson"

# Create aliases for quick reference
outlook-cli contacts alias set fred freddie@outlook.com
outlook-cli contacts alias set wilma wilma@outlook.com

# List aliases
outlook-cli contacts alias list

# Remove an alias
outlook-cli contacts alias remove fred
```

### Delegate Access

Access another user's mailbox if they've granted you delegate permissions:

```bash
# Read fred's inbox
outlook-cli --as fred mail inbox

# Create draft in fred's mailbox
outlook-cli --as fred mail draft --to wilma --subject "Hello" --body "Hi" --yes

# Send an existing draft on behalf of fred
outlook-cli --as fred mail send DRAFT_ID --yes

# View fred's calendar
outlook-cli --as fred calendar today
```

See [Delegate Access Guide](docs/DELEGATE-ACCESS.md) for full setup and usage.

### Watch Mode (Real-Time Events)

Monitor mailbox and calendar for changes in real-time:

```bash
# Watch for new emails and calendar changes
outlook-cli watch

# JSONL output for piping to an AI agent
outlook-cli watch --jsonl | my-agent-process

# Watch mail only, check every 30 seconds
outlook-cli watch --no-calendar --interval 30

# Watch a specific folder
outlook-cli watch --folder "Important" --no-calendar
```

See [Watch Mode Guide](docs/WATCH-MODE.md) for full documentation.

## Multi-Account

```bash
# Add accounts
outlook-cli account add personal --client-id YOUR_CLIENT_ID
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant TENANT_ID

# Authenticate each
outlook-cli auth login --account personal
outlook-cli auth login --account work --device-code

# Use with any command
outlook-cli mail inbox --account work
outlook-cli calendar today --account personal

# Set default
outlook-cli account set-default work

# List accounts
outlook-cli account list
```

See [Multi-Account Guide](docs/MULTI-ACCOUNT.md) for details.

## Global Options

| Flag | Description |
|---|---|
| `--account <alias>` | Use a specific account |
| `--as <email>` | Access another user's mailbox as delegate |
| `--format <type>` | Output format: `text` (default), `json`, `markdown`, `html` |
| `--json` | Shorthand for `--format json` |
| `--output <file>` | Write output to a file instead of stdout |
| `--verbose` | Enable verbose logging |
| `--yes` | Skip confirmation prompts (for scripting) |

### Output Formats

| Format | Best for | Description |
|---|---|---|
| `text` | Terminal / human reading | Fixed-width columns, Unicode markers |
| `json` | Agent parsing | Structured JSON, pipe to `jq` |
| `markdown` | Agent rendering / docs | Markdown tables, headings |
| `html` | Embedding / email | HTML tables with proper escaping |

```bash
# Default text output
outlook-cli mail inbox

# JSON for agents
outlook-cli mail inbox --json

# Markdown for documentation
outlook-cli mail inbox --format markdown

# HTML saved to file
outlook-cli mail inbox --format html --output inbox.html

# Combine with --output to save any format to a file
outlook-cli calendar today --format markdown --output today.md
```

## JSON Input Files

Every command supports `--input <file>` to load parameters from a JSON file instead of (or in addition to) CLI flags. This is designed for AI agents that build JSON files and execute commands without complex CLI argument parsing.

Use `-` as the file path to read JSON from stdin.

**CLI flags always override JSON values.** You can combine both: load defaults from a JSON file and override specific fields on the command line.

### Examples

**Create a draft email:**
```bash
outlook-cli mail draft --input draft.json --yes --json
```
```json
{
  "to": ["bob@example.com", "carol@example.com"],
  "cc": ["dave@example.com"],
  "subject": "Project Update",
  "bodyFile": "/path/to/email-body.html",
  "importance": "high"
}
```

**Reply to a message:**
```bash
outlook-cli mail reply --input reply.json --yes --json
```
```json
{
  "messageId": "AAMkAG...",
  "bodyFile": "/tmp/reply-body.txt",
  "replyAll": true
}
```

**Forward a message:**
```bash
outlook-cli mail forward --input forward.json --yes --json
```
```json
{
  "messageId": "AAMkAG...",
  "to": ["recipient@example.com"],
  "comment": "FYI — please review"
}
```

**Create a calendar event:**
```bash
outlook-cli calendar create --input event.json --yes --json
```
```json
{
  "subject": "Team Standup",
  "start": "2026-01-15T09:00:00",
  "end": "2026-01-15T09:30:00",
  "timezone": "America/Los_Angeles",
  "location": "Room A",
  "attendees": ["alice@example.com", "bob@example.com"],
  "bodyFile": "/tmp/agenda.html"
}
```

**Search the inbox:**
```bash
outlook-cli mail inbox --input query.json --json
```
```json
{
  "top": 10,
  "unread": true,
  "folder": "Inbox"
}
```

**Pipe JSON from stdin:**
```bash
echo '{"to":"bob@example.com","subject":"Hello","body":"Hi Bob"}' | outlook-cli mail draft --input - --yes --json
```

### Body from Files

All commands that accept a body (`draft`, `reply`, `forward`, `calendar create`) support:

| Option | JSON key | Description |
|---|---|---|
| `--body <text>` | `body` | Inline body text |
| `--body-file <path>` | `bodyFile` | Read body from a file |
| `--body-content-type <type>` | `bodyContentType` | `Text` (default) or `HTML` |

**Auto-detection:** If `bodyFile` ends in `.html` or `.htm` and no explicit `bodyContentType` is set, the content type is automatically set to `HTML`.

**Precedence:** `bodyFile` takes priority over inline `body`.

### JSON Schema Reference

See [docs/JSON-INPUT.md](docs/JSON-INPUT.md) for the complete JSON schema for every command.

## AI Agent Integration

### OpenClaw

Install as a skill:
```bash
# Symlink the skill folder
ln -s /path/to/outlook-cli/skill ~/.openclaw/skills/outlook
```

See [skill/SKILL.md](skill/SKILL.md) for the full tool definitions.

### NanoClaw

Install in the container and mount `~/.outlook-cli/` for token persistence:
```bash
git clone https://github.com/jeffstall/outlook-cli.git /opt/outlook-cli
cd /opt/outlook-cli && npm install && npm link
outlook-cli auth login --device-code --client-id YOUR_CLIENT_ID
```

See [skill/NANOCLAW.md](skill/NANOCLAW.md) for container setup.

## Security

- **No Mail.Send** — The Azure app registration excludes `Mail.Send` permission. `Mail.Send.Shared` (delegate send-on-behalf-of) is allowed and is a completely separate permission. The code validates tokens and rejects any containing `Mail.Send` as defense-in-depth.
- **Encrypted tokens** — AES-256-GCM with PBKDF2 (310K iterations)
- **Delegate send only** — Direct sending from your own account is blocked; delegate send-on-behalf-of requires the mailbox owner to grant you permission
- **Confirmation prompts** — Write operations require confirmation (bypass with `--yes`)

See [Security Model](docs/SECURITY.md) for the full threat model and architecture.

## Configuration

### Environment Variables

| Variable | Description | Default |
|---|---|---|
| `OUTLOOK_CLI_CLIENT_ID` | Azure app client ID | (none) |
| `OUTLOOK_CLI_TENANT_ID` | Azure AD tenant ID | `common` |
| `OUTLOOK_CLI_PASSPHRASE` | Token cache encryption passphrase | Machine-derived |
| `OUTLOOK_CLI_LOG_LEVEL` | Logging level | `warn` |

### Config File

Optional: `~/.outlook-cli/config.json`

## Development

```bash
git clone https://github.com/jeffstall/outlook-cli.git
cd outlook-cli
npm install
npm test              # Run all tests (160+ tests)
npm run test:verbose  # With detailed output
npm run test:coverage # With coverage report
node bin/outlook-cli.js --help
```

See [Testing Guide](docs/TESTING.md) and [Directory Structure](docs/DIRECTORY-STRUCTURE.md) for project layout and testing information.

## License

MIT — see [LICENSE](LICENSE)
