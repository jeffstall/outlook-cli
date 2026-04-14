# Watch Mode — Real-Time Event Monitoring

The `outlook-cli watch` command monitors your mailbox and calendar for changes in real-time using [Microsoft Graph delta queries](https://learn.microsoft.com/en-us/graph/delta-query-overview).

## Quick Start

```bash
# Watch with default settings (mail + calendar, 60s interval)
outlook-cli watch --account my-account

# Watch mail only, check every 30 seconds
outlook-cli watch --no-calendar --interval 30

# Watch in JSONL mode for piping to an AI agent
outlook-cli watch --jsonl | my-agent-process

# Watch a specific mail folder
outlook-cli watch --folder "Important" --no-calendar

# Include heartbeat signals every 5 minutes
outlook-cli watch --heartbeat --heartbeat-interval 300
```

## How It Works

### Delta Queries (Not Webhooks)

Mobile Outlook uses push notifications (webhooks), but those require a publicly-accessible HTTPS endpoint. A CLI tool can't provide that. Instead, we use **delta queries** — an efficient pull-based approach:

1. **Initial sync**: The first call fetches all existing items and establishes a baseline. No events are emitted (you don't want hundreds of "new message" alerts for old mail).
2. **Incremental sync**: Each subsequent call returns **only what changed** since the last check — new, modified, or deleted items.
3. **Delta tokens**: Microsoft Graph returns a `deltaLink` token that encodes the sync state. We persist it to disk (`~/.outlook-cli/delta-{alias}.json`) so restarts pick up where they left off.

This makes even frequent polling (every 30 seconds) very efficient — most calls return zero changes.

### Event Types

| Event Type | Description |
|---|---|
| `mail.changed` | New or modified email message |
| `mail.removed` | Deleted email message |
| `calendar.changed` | New or modified calendar event |
| `calendar.removed` | Deleted calendar event |
| `sync.status` | Informational (initial sync, errors) |
| `heartbeat` | Periodic liveness signal |

## Output Modes

### Text Mode (Default)

Human-readable notifications with timestamps and icons:

```
[14:32:05] ℹ️  Watch started
[14:32:06] ℹ️  Mail baseline: 47 messages in Inbox
[14:32:07] ℹ️  Calendar baseline: 12 events in next 30 days
[14:32:07] ℹ️  Initial sync complete. Watching for changes...
[14:33:07] 📧 Mail from alice@example.com: "Meeting notes" (unread)
         Hi everyone, here are the notes from today's...
[14:34:07] 📅 Calendar: "Team Standup" at 1/15/2024, 10:00:00 AM
         📍 Conference Room B
```

### JSONL Mode (for Agents)

One JSON object per line — designed for piping to AI agents:

```bash
outlook-cli watch --jsonl
```

```json
{"type":"sync.status","timestamp":"2024-01-15T14:32:05.123Z","data":{"message":"Watch started","account":"my-account","watching":{"mail":"Inbox","calendar":true},"interval":"60s"}}
{"type":"mail.changed","timestamp":"2024-01-15T14:33:07.456Z","data":{"id":"AAMk...","subject":"Meeting notes","from":"alice@example.com","receivedDateTime":"2024-01-15T14:33:00Z","isRead":false,"bodyPreview":"Hi everyone...","importance":"normal","hasAttachments":false}}
{"type":"calendar.changed","timestamp":"2024-01-15T14:34:07.789Z","data":{"id":"AAMk...","subject":"Team Standup","start":{"dateTime":"2024-01-15T10:00:00","timeZone":"Pacific Standard Time"},"end":{"dateTime":"2024-01-15T10:30:00","timeZone":"Pacific Standard Time"},"location":"Conference Room B","organizer":"bob@example.com"}}
```

## OpenClaw / NanoClaw Integration

An AI agent can consume the JSONL stream to react to real-time changes:

```bash
# Start watch in background, pipe to agent
outlook-cli watch --jsonl --account work --heartbeat | process-events.sh
```

The agent reads lines from stdin, parses each as JSON, and acts accordingly:

```javascript
// Example agent event processing
process.stdin.on('data', (chunk) => {
  for (const line of chunk.toString().split('\n').filter(Boolean)) {
    const event = JSON.parse(line);
    if (event.type === 'mail.changed' && !event.data.isRead) {
      console.log(`New email from ${event.data.from}: ${event.data.subject}`);
      // Trigger agent action...
    }
  }
});
```

## Options

| Option | Default | Description |
|---|---|---|
| `--interval <seconds>` | 60 | Poll interval (minimum: 30) |
| `--no-mail` | watch mail | Disable mail watching |
| `--no-calendar` | watch calendar | Disable calendar watching |
| `--folder <name>` | Inbox | Mail folder to watch |
| `--jsonl` | text | Output as JSON Lines |
| `--heartbeat` | off | Emit periodic heartbeat events |
| `--heartbeat-interval <s>` | 300 | Heartbeat interval in seconds |
| `--account <alias>` | default | Account to watch |
| `--as <email>` | own mailbox | Watch a delegate mailbox |

## Delta Token Management

Delta tokens are stored in `~/.outlook-cli/delta-{alias}.json`:

```json
{
  "mail:Inbox": "https://graph.microsoft.com/v1.0/me/mailFolders/Inbox/messages/delta?$deltatoken=...",
  "calendar:rolling30d": "https://graph.microsoft.com/v1.0/me/calendarView/delta?$deltatoken=..."
}
```

- **Persistence**: Tokens survive process restarts — only new changes are reported
- **Expiry**: Tokens expire after ~30 days of inactivity; automatic fallback to full re-sync
- **Reset**: Delete the file to force a full re-sync on next watch start

## Graceful Shutdown

Press `Ctrl+C` to stop the watcher. It will:
1. Complete any in-progress delta query
2. Save delta tokens to disk
3. Exit cleanly
