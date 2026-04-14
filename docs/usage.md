# Command-Line Reference

Complete reference for all outlook-cli commands and options.

## Synopsis

```
outlook-cli [command] [options]
```

## Global Options

| Option | Description | Default |
|---|---|---|
| `--account <alias>` | Use a specific account | Default account |
| `--as <email>` | Access another user's mailbox as delegate | — |
| `--format <fmt>` | Output format: `text`, `json`, `markdown`, `html` | `text` |
| `--json` | Shorthand for `--format json` | — |
| `--output <file>` | Write output to file instead of stdout | stdout |
| `--input <file>` | Read parameters from JSON file (use `-` for stdin) | — |
| `--verbose` | Enable verbose logging | off |
| `--yes` | Skip confirmation prompts | off |

## Authentication

### `auth login`

Authenticate with Microsoft and cache tokens.

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID

# Device code flow (for headless environments)
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code

# Specify tenant (for work/school accounts)
outlook-cli auth login --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com

# Login to a specific account
outlook-cli auth login --account work
```

| Option | Description | Default |
|---|---|---|
| `--client-id <id>` | Azure app client ID | `OUTLOOK_CLI_CLIENT_ID` env var |
| `--device-code` | Use device code flow | Interactive browser flow |
| `--tenant <id>` | Azure AD tenant ID | `common` |

### `auth logout`

Clear cached tokens for the current (or specified) account.

```bash
outlook-cli auth logout
outlook-cli auth logout --account work
```

### `auth status`

Show authentication status and token information.

```bash
outlook-cli auth status
outlook-cli auth status --account work
```

**Example output (text):**
```
Account:  personal
Status:   Authenticated
User:     john@outlook.com
Expires:  2026-01-15 14:30:00
Scopes:   User.Read Mail.Read Mail.ReadWrite Calendars.Read offline_access
```

**Example output (JSON):**
```bash
outlook-cli auth status --json
```
```json
{
  "account": "personal",
  "authenticated": true,
  "user": "john@outlook.com",
  "expires": "2026-01-15T14:30:00.000Z",
  "scopes": ["User.Read", "Mail.Read", "Mail.ReadWrite", "Calendars.Read", "offline_access"]
}
```

## Account Management

### `account add <alias>`

Add a new account.

```bash
outlook-cli account add personal --client-id YOUR_CLIENT_ID
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com
```

| Option | Description | Default |
|---|---|---|
| `--client-id <id>` | Azure app client ID | Required |
| `--tenant <id>` | Azure AD tenant ID | `common` |

### `account remove <alias>`

Remove an account and its cached tokens.

```bash
outlook-cli account remove work
```

### `account list`

List all configured accounts.

```bash
outlook-cli account list
```

**Example output:**
```
  personal  (default)  john@outlook.com
  work                 john@contoso.com
```

### `account set-default <alias>`

Set the default account.

```bash
outlook-cli account set-default work
```

## Email

### `mail inbox`

List inbox messages.

```bash
outlook-cli mail inbox
outlook-cli mail inbox --top 10 --unread
outlook-cli mail inbox --folder "Sent Items"
outlook-cli mail inbox --json
```

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Number of messages to return | 25 |
| `--unread` | Show unread messages only | all |
| `--folder <name>` | Mail folder name | `Inbox` |

**Example output (text):**
```
 ● AAMkAG...  alice@example.com     Quarterly Report       2026-01-15 09:30
   AAMkAG...  bob@example.com       Meeting Notes          2026-01-14 16:45
   AAMkAG...  carol@example.com     Project Update         2026-01-14 11:20
```

**Example output (JSON):**
```json
{
  "messages": [
    {
      "id": "AAMkAG...",
      "from": "alice@example.com",
      "subject": "Quarterly Report",
      "receivedDateTime": "2026-01-15T09:30:00Z",
      "isRead": false
    }
  ]
}
```

### `mail read <messageId>`

Read a specific message.

```bash
outlook-cli mail read AAMkAG...
outlook-cli mail read AAMkAG... --plain
outlook-cli mail read AAMkAG... --json
```

| Option | Description | Default |
|---|---|---|
| `--plain` | Request plain text body | HTML body |

### `mail search <query>`

Search messages using Microsoft Graph search syntax.

```bash
outlook-cli mail search "quarterly report"
outlook-cli mail search "from:alice subject:meeting"
outlook-cli mail search "hasAttachments:true" --top 5
```

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Max results | 25 |

### `mail folders`

List mail folders.

```bash
outlook-cli mail folders
outlook-cli mail folders --json
```

### `mail draft`

Create a draft message (not sent).

```bash
outlook-cli mail draft --to "bob@example.com" --subject "Hello" --body "Hi Bob"
outlook-cli mail draft --to "bob@example.com,carol@example.com" --subject "Report" --body-file report.html
outlook-cli mail draft --input draft.json --yes --json
```

| Option | Description | Default |
|---|---|---|
| `--to <emails>` | Recipient(s), comma-separated | Required |
| `--subject <text>` | Subject line | Required |
| `--body <text>` | Body text | — |
| `--body-file <path>` | Read body from file | — |
| `--body-type <type>` | `Text` or `HTML` | `Text` (auto-detected from file extension) |
| `--cc <emails>` | CC recipients, comma-separated | — |
| `--bcc <emails>` | BCC recipients, comma-separated | — |
| `--importance <level>` | `normal`, `low`, or `high` | `normal` |

### `mail reply <messageId>`

Create a reply draft.

```bash
outlook-cli mail reply AAMkAG... --body "Thanks!"
outlook-cli mail reply AAMkAG... --body-file response.html --body-type HTML
outlook-cli mail reply AAMkAG... --reply-all --body "Noted"
```

| Option | Description | Default |
|---|---|---|
| `--body <text>` | Reply body | Required |
| `--body-type <type>` | `Text` or `HTML` | `Text` |
| `--reply-all` | Reply to all recipients | Reply to sender only |

### `mail forward <messageId>`

Create a forward draft.

```bash
outlook-cli mail forward AAMkAG... --to "carol@example.com"
outlook-cli mail forward AAMkAG... --to "carol@example.com" --comment "FYI"
```

| Option | Description | Default |
|---|---|---|
| `--to <emails>` | Forward to, comma-separated | Required |
| `--comment <text>` | Comment to include | — |

### `mail move <messageId>`

Move a message to a different folder.

```bash
outlook-cli mail move AAMkAG... --folder Archive
outlook-cli mail move AAMkAG... --folder "Deleted Items"
```

| Option | Description | Default |
|---|---|---|
| `--folder <name>` | Destination folder name | Required |

### `mail flag <messageId>`

Flag or unflag a message.

```bash
outlook-cli mail flag AAMkAG...
outlook-cli mail flag AAMkAG... --unflag
```

| Option | Description | Default |
|---|---|---|
| `--unflag` | Remove flag | Set flag |

### `mail mark-read <messageId>`

Mark a message as read or unread.

```bash
outlook-cli mail mark-read AAMkAG...
outlook-cli mail mark-read AAMkAG... --unread
```

| Option | Description | Default |
|---|---|---|
| `--unread` | Mark as unread | Mark as read |

### `mail send <messageId>`

Send a draft message.

```bash
outlook-cli mail send AAMkAG...
outlook-cli mail send AAMkAG... --yes    # Skip confirmation
```

## Calendar

### `calendar today`

Show today's events.

```bash
outlook-cli calendar today
outlook-cli calendar today --tz "America/Los_Angeles"
outlook-cli calendar today --json
```

| Option | Description | Default |
|---|---|---|
| `--tz <timezone>` | IANA timezone name | System timezone |

**Example output (text):**
```
09:00 - 09:30  Team Standup              Conference Room A
10:00 - 11:00  Design Review             Teams Meeting
14:00 - 15:00  1:1 with Manager          Manager's Office
```

### `calendar week`

Show this week's events.

```bash
outlook-cli calendar week
outlook-cli calendar week --tz "Europe/London"
```

| Option | Description | Default |
|---|---|---|
| `--tz <timezone>` | IANA timezone name | System timezone |

### `calendar range`

Show events in a date range.

```bash
outlook-cli calendar range --start 2026-01-15 --end 2026-01-22
outlook-cli calendar range --start 2026-01-15 --end 2026-01-22 --json
```

| Option | Description | Default |
|---|---|---|
| `--start <date>` | Start date (ISO 8601) | Required |
| `--end <date>` | End date (ISO 8601) | Required |
| `--tz <timezone>` | IANA timezone name | System timezone |

### `calendar view <eventId>`

View details of a specific event.

```bash
outlook-cli calendar view AAMkAG...
outlook-cli calendar view AAMkAG... --json
```

### `calendar list-calendars`

List available calendars.

```bash
outlook-cli calendar list-calendars
outlook-cli calendar list-calendars --json
```

### `calendar create`

Create a new calendar event.

```bash
outlook-cli calendar create \
  --subject "Team Standup" \
  --start "2026-01-15T09:00:00" \
  --end "2026-01-15T09:30:00" \
  --attendees "alice@example.com,bob@example.com" \
  --location "Conference Room A"

outlook-cli calendar create --input event.json --yes --json
```

| Option | Description | Default |
|---|---|---|
| `--subject <text>` | Event subject | Required |
| `--start <datetime>` | Start date/time (ISO 8601) | Required |
| `--end <datetime>` | End date/time (ISO 8601) | Required |
| `--tz <timezone>` | IANA timezone name | System timezone |
| `--body <text>` | Event body / description | — |
| `--body-file <path>` | Read body from file | — |
| `--body-type <type>` | `Text` or `HTML` | `Text` |
| `--location <text>` | Location | — |
| `--attendees <emails>` | Attendees, comma-separated | — |

## Contacts

### `contacts search <query>`

Search contacts and the Global Address List (GAL).

```bash
outlook-cli contacts search "Alice Johnson"
outlook-cli contacts search "alice" --top 5
outlook-cli contacts search "Alice" --json
```

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Maximum number of results | 10 |

### `contacts alias set <name> <email>`

Create or update a contact alias.

```bash
outlook-cli contacts alias set fred freddie@outlook.com
```

### `contacts alias remove <name>`

Remove a contact alias.

```bash
outlook-cli contacts alias remove fred
```

### `contacts alias list`

List all configured aliases.

```bash
outlook-cli contacts alias list
outlook-cli contacts alias list --json
```

**Example output (text):**
```
fred    freddie@outlook.com
wilma   wilma@outlook.com
boss    jane.smith@contoso.com
```

## Watch Mode

### `watch`

Watch for mailbox and calendar changes using delta queries.

```bash
# Watch for all changes
outlook-cli watch

# JSONL output for piping to an agent
outlook-cli watch --jsonl | my-agent-process

# Mail only, 30-second interval
outlook-cli watch --no-calendar --interval 30

# Watch a specific folder
outlook-cli watch --folder "Important" --no-calendar

# Multi-job rules engine
outlook-cli watch --config watch-rules.json

# Validate config without running
outlook-cli watch --config watch-rules.json --validate
```

| Option | Description | Default |
|---|---|---|
| `--config <file>` | Watch config JSON for multi-job rules engine | — |
| `--validate` | Validate config file without running | — |
| `--interval <seconds>` | Poll interval in seconds | 60 |
| `--folder <name>` | Watch specific mail folder | Inbox |
| `--no-calendar` | Skip calendar watching | Watch both |
| `--no-mail` | Skip mail watching | Watch both |
| `--jsonl` | Output changes as JSON Lines | text |

See [WATCH-MODE.md](WATCH-MODE.md) for the full rules engine documentation.

## Delegate Access

Use `--as` to access another user's mailbox:

```bash
outlook-cli --as fred mail inbox
outlook-cli --as fred mail draft --to wilma --subject "Hello" --body "Hi" --yes
outlook-cli --as fred mail send DRAFT_ID --yes
outlook-cli --as fred calendar today
```

See [DELEGATE-ACCESS.md](DELEGATE-ACCESS.md) for setup instructions.

## JSON Input

Every command supports `--input <file>` to load parameters from a JSON file:

```bash
outlook-cli mail draft --input draft.json --yes --json
echo '{"to":"bob@example.com","subject":"Hi"}' | outlook-cli mail draft --input - --yes
```

CLI flags always override JSON values. See [JSON-INPUT.md](JSON-INPUT.md) for the complete schema.

## Output Formats

| Format | Flag | Best for |
|---|---|---|
| Text | `--format text` (default) | Terminal / human reading |
| JSON | `--format json` or `--json` | Agent parsing, piping to `jq` |
| Markdown | `--format markdown` | Documentation, agent rendering |
| HTML | `--format html` | Embedding, saving to file |

```bash
outlook-cli mail inbox                              # text (default)
outlook-cli mail inbox --json                       # JSON
outlook-cli mail inbox --format markdown             # markdown
outlook-cli mail inbox --format html --output inbox.html  # HTML to file
```

## Related Documentation

- [architecture.md](architecture.md) — How it all works
- [AZURE-SETUP.md](AZURE-SETUP.md) — Azure app registration setup
- [SECURITY.md](SECURITY.md) — Security model and threat analysis
- [MULTI-ACCOUNT.md](MULTI-ACCOUNT.md) — Multi-account configuration
- [DELEGATE-ACCESS.md](DELEGATE-ACCESS.md) — Delegate access setup
- [WATCH-MODE.md](WATCH-MODE.md) — Watch mode and rules engine
- [JSON-INPUT.md](JSON-INPUT.md) — JSON input file schemas
