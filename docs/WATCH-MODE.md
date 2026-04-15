# Watch Mode — Real-Time Event Monitoring

The `outlook-cli watch` command monitors your mailbox and calendar for changes using [Microsoft Graph](https://learn.microsoft.com/en-us/graph/overview). Three notification modes are available:

| Mode | Latency | Setup | Best For |
|---|---|---|---|
| `--mode poll` (default) | 30–60s | None | General monitoring |
| `--mode fast-poll` | 5–60s adaptive | None | Quick response without external deps |
| `--mode webhook` | ~1–5s push | Tunnel tool (cloudflared) | Gateway/agent integration |

## Quick Start

```bash
# Default: poll mode (delta queries every 60 seconds)
outlook-cli watch --account my-account

# Fast-poll: adaptive 5–60 second polling (speeds up on activity)
outlook-cli watch --mode fast-poll --interval 10

# Webhook: near-instant push notifications via Microsoft Graph subscriptions
outlook-cli watch --mode webhook

# JSONL mode for piping to an AI agent
outlook-cli watch --mode webhook --jsonl | my-agent-process

# Watch mail only, specific folder
outlook-cli watch --no-calendar --folder "Important"

# Include heartbeat signals every 5 minutes
outlook-cli watch --heartbeat --heartbeat-interval 300
```

## Watch Modes

### Poll Mode (Default)

Uses Microsoft Graph **delta queries** — an efficient pull-based approach:

1. **Initial sync**: Fetches all existing items and establishes a baseline (no events emitted).
2. **Incremental sync**: Each subsequent call returns **only what changed** since the last check.
3. **Delta tokens**: Sync state is persisted to `~/.outlook-cli/delta-{alias}.json`, surviving restarts.

Minimum interval: 30 seconds. Default: 60 seconds.

### Fast-Poll Mode

Same delta query mechanism but with **adaptive polling**:

- Starts at the configured interval (minimum 5 seconds)
- When changes are detected, drops to 5-second polling
- When no changes are found, backs off by 1.5× each cycle
- Caps at the configured `--interval` value

This gives near-instant response during active conversation while conserving API calls during quiet periods.

```bash
# Adaptive polling: 5–30 second range
outlook-cli watch --mode fast-poll --interval 30

# Aggressive: 5–10 second range (for gateway use)
outlook-cli watch --mode fast-poll --interval 10
```

### Webhook Mode

Uses **Microsoft Graph change notifications** (push-based). Microsoft Graph POSTs to a webhook URL when changes occur, delivering notifications within ~1–5 seconds.

Since the CLI runs on your local machine (not a public server), a **tunnel** exposes the local webhook server to the internet:

```
Microsoft Graph ──POST──→ Tunnel (cloudflared) ──→ localhost:PORT ──→ outlook-cli
```

**Supported tunnels:**

| Tunnel | Install | Notes |
|---|---|---|
| `cloudflared` (default) | `winget install Cloudflare.cloudflared` | Free, no signup for quick tunnels |
| `localtunnel` | `npx localtunnel` (auto-installed) | NPM package, zero config |
| `ngrok` | `winget install Ngrok.Ngrok` | Popular, optional free signup |

```bash
# Webhook with default tunnel (cloudflared)
outlook-cli watch --mode webhook

# Webhook with specific tunnel
outlook-cli watch --mode webhook --tunnel ngrok

# Webhook with custom port
outlook-cli watch --mode webhook --webhook-port 3000
```

**Reliability features:**
- Auto-renews Graph subscriptions before expiry (~3 days for personal accounts)
- Runs delta query reconciliation every 5 minutes as safety net for missed notifications
- Graceful shutdown: deletes subscriptions, stops tunnel, closes server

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
| `--mode <mode>` | poll | Watch mode: `poll`, `fast-poll`, or `webhook` |
| `--interval <seconds>` | 60 | Poll/fast-poll interval (min: 30 for poll, 5 for fast-poll) |
| `--tunnel <type>` | cloudflared | Tunnel for webhook mode: `cloudflared`, `ngrok`, `localtunnel` |
| `--webhook-port <port>` | random | Local port for webhook server |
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
3. Delete Graph webhook subscriptions (webhook mode)
4. Stop tunnel process (webhook mode)
5. Exit cleanly

## Gateway Integration

For OpenClaw and NanoClaw integration, use the provided scripts in `skill/openclaw/` and `skill/nanoclaw/`. These scripts automatically:
- Detect the best watch mode (webhook if tunnel available, fast-poll otherwise)
- Configure JSONL output for agent consumption
- Handle binary detection and account selection

See `skill/openclaw/SKILL.md` and `skill/nanoclaw/SKILL.md` for full setup instructions.
