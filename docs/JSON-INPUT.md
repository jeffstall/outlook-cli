# JSON Input Reference

Every `outlook-cli` command accepts `--input <file>` to load parameters from a JSON file. Use `-` to read from stdin.

**CLI flags always take precedence** over JSON values. You can combine both approaches.

## Mail Commands

### `mail inbox`

```json
{
  "top": 25,
  "unread": true,
  "folder": "Inbox"
}
```

| Key | Type | Default | Description |
|---|---|---|---|
| `top` | number | `25` | Number of messages to return |
| `unread` | boolean | `false` | Show only unread messages |
| `folder` | string | `"Inbox"` | Mail folder name |

### `mail read`

```json
{
  "messageId": "AAMkAG...",
  "plain": true
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | Message ID (or pass as positional arg) |
| `plain` | boolean | no | Request plain text body |

### `mail search`

```json
{
  "query": "from:bob subject:meeting",
  "top": 10
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `query` | string | yes | Search query (or pass as positional arg) |
| `top` | number | no | Number of results (default: 25) |

### `mail draft`

```json
{
  "to": ["bob@example.com", "carol@example.com"],
  "cc": ["dave@example.com"],
  "bcc": ["eve@example.com"],
  "subject": "Project Update",
  "body": "Inline body text",
  "bodyFile": "/path/to/email-body.html",
  "bodyContentType": "HTML",
  "importance": "high"
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `to` | string or string[] | yes | Recipient email(s) |
| `cc` | string or string[] | no | CC recipients |
| `bcc` | string or string[] | no | BCC recipients |
| `subject` | string | yes | Email subject |
| `body` | string | no | Inline body text |
| `bodyFile` | string | no | Path to body file (overrides `body`) |
| `bodyContentType` | string | no | `"Text"` (default) or `"HTML"`. Auto-detected from `.html`/`.htm` file extension. |
| `importance` | string | no | `"low"`, `"normal"` (default), or `"high"` |

### `mail reply`

```json
{
  "messageId": "AAMkAG...",
  "body": "Thanks for the update!",
  "bodyFile": "/path/to/reply.html",
  "bodyContentType": "HTML",
  "replyAll": true
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | ID of message to reply to |
| `body` | string | no | Reply body text |
| `bodyFile` | string | no | Path to reply body file |
| `bodyContentType` | string | no | `"Text"` (default) or `"HTML"` |
| `replyAll` | boolean | no | Reply to all recipients |

### `mail forward`

```json
{
  "messageId": "AAMkAG...",
  "to": ["recipient@example.com"],
  "comment": "FYI — please review",
  "bodyFile": "/path/to/comment.txt",
  "bodyContentType": "Text"
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | ID of message to forward |
| `to` | string or string[] | yes | Forward recipients |
| `comment` | string | no | Comment to add (inline) |
| `bodyFile` | string | no | Path to comment file (overrides `comment`) |
| `bodyContentType` | string | no | `"Text"` (default) or `"HTML"` |

### `mail move`

```json
{
  "messageId": "AAMkAG...",
  "folder": "Archive"
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | ID of message to move |
| `folder` | string | yes | Destination folder name or ID |

### `mail flag`

```json
{
  "messageId": "AAMkAG...",
  "unflag": false
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | ID of message to flag |
| `unflag` | boolean | no | Remove flag instead of adding |

### `mail mark-read`

```json
{
  "messageId": "AAMkAG...",
  "unread": false
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `messageId` | string | yes | ID of message |
| `unread` | boolean | no | Mark as unread instead of read |

## Calendar Commands

### `calendar today` / `calendar week`

```json
{
  "timezone": "America/Los_Angeles"
}
```

| Key | Type | Default | Description |
|---|---|---|---|
| `timezone` | string | System timezone | IANA timezone name |

### `calendar range`

```json
{
  "start": "2026-01-15",
  "end": "2026-01-22",
  "timezone": "America/New_York"
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `start` | string | yes | Start date (ISO 8601) |
| `end` | string | yes | End date (ISO 8601) |
| `timezone` | string | no | IANA timezone name |

### `calendar view`

```json
{
  "eventId": "AAMkAG..."
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `eventId` | string | yes | Event ID (or pass as positional arg) |

### `calendar create`

```json
{
  "subject": "Team Standup",
  "start": "2026-01-15T09:00:00",
  "end": "2026-01-15T09:30:00",
  "timezone": "America/Los_Angeles",
  "location": "Conference Room A",
  "attendees": ["alice@example.com", "bob@example.com"],
  "body": "Weekly sync meeting agenda",
  "bodyFile": "/path/to/agenda.html",
  "bodyContentType": "HTML"
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `subject` | string | yes | Event subject/title |
| `start` | string | yes | Start date/time (ISO 8601) |
| `end` | string | yes | End date/time (ISO 8601) |
| `timezone` | string | no | IANA timezone (default: system timezone) |
| `location` | string | no | Event location |
| `attendees` | string or string[] | no | Attendee emails |
| `body` | string | no | Event body/description |
| `bodyFile` | string | no | Path to body file |
| `bodyContentType` | string | no | `"Text"` (default) or `"HTML"` |

## Contacts Commands

### `contacts search`

```json
{
  "query": "Alice Johnson",
  "top": 10
}
```

| Key | Type | Required | Description |
|---|---|---|---|
| `query` | string | yes | Search query (or pass as positional arg) |
| `top` | number | no | Number of results (default: 25) |

## Body Content

All commands that accept body content support three approaches:

1. **Inline text:** `"body": "Hello world"`
2. **From file:** `"bodyFile": "/path/to/content.html"`
3. **CLI flag:** `--body "text"` or `--body-file /path/to/file`

**Precedence:** `bodyFile` > `body` (file always wins)

**Content type auto-detection:** When using `bodyFile`, if the file extension is `.html` or `.htm`, the content type is automatically set to `HTML`. Override with `"bodyContentType": "Text"`.

## Piping from Stdin

Use `--input -` to read JSON from stdin:

```bash
# From a pipe
echo '{"to":"bob@example.com","subject":"Hello","body":"Hi"}' | outlook-cli mail draft --input - --yes --json

# From a heredoc
outlook-cli mail draft --input - --yes --json <<EOF
{
  "to": ["bob@example.com"],
  "subject": "Weekly Report",
  "bodyFile": "/tmp/report.html"
}
EOF
```

## Agent Workflow

A typical AI agent workflow:

1. Agent builds a JSON file with the command parameters
2. Agent runs `outlook-cli <command> --input request.json --yes --json`
3. Agent parses the JSON output
4. Agent uses the result (e.g., message IDs) for follow-up commands

```bash
# Agent creates draft
outlook-cli mail draft --input draft.json --yes --json > result.json

# Agent reads the result to get the draft ID
# Then could forward, move, or take other actions
```
