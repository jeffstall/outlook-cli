# Diagnostics — Logs, Telemetry, and Doctor

outlook-cli includes built-in diagnostics for troubleshooting, auditing, and monitoring.

## Operations Log (`outlook-cli log`)

Every CLI command is automatically recorded in a SQLite database at `~/.outlook-cli/outlook-cli.db`. This provides an audit trail of all operations, their status, duration, and any errors.

### Search the Log

```bash
# Show recent operations (default: last 50)
outlook-cli log search

# Filter by account
outlook-cli log search --account work

# Filter by command
outlook-cli log search --operation "mail inbox"

# Filter by status
outlook-cli log search --status failed

# Operations since a specific date
outlook-cli log search --since 2024-01-01

# Trace a full request chain by correlation ID
outlook-cli log search --correlation-id abc-123-def

# Limit results
outlook-cli log search --limit 10

# JSON output
outlook-cli log search --json
```

### Operations Summary

```bash
# Summary of the last 7 days
outlook-cli log summary

# Summary of the last 30 days
outlook-cli log summary --days 30

# JSON output
outlook-cli log summary --json
```

The summary includes:
- Total operations and error rate
- Average latency
- Throttle events (429 responses from Microsoft Graph)
- Daily activity chart
- Top commands by frequency
- Per-account breakdown

### Log Options

| Option | Description |
|---|---|
| `-a, --account <alias>` | Filter by account |
| `-o, --operation <op>` | Filter by command/operation name |
| `-s, --since <date>` | Only operations after this date (ISO 8601) |
| `--status <status>` | Filter by status: `started`, `completed`, `failed` |
| `--correlation-id <id>` | Trace all operations with this correlation ID |
| `-n, --limit <n>` | Max results (default: 50) |
| `-d, --days <n>` | Summary window (default: 7) |

### Correlation IDs

Every CLI invocation gets a unique correlation ID. Multi-step operations (e.g., watch mode doing delta queries) share the same correlation ID, so you can trace the full chain:

```bash
# Find a failed operation
outlook-cli log search --status failed --limit 1 --json

# Trace the full chain
outlook-cli log search --correlation-id <id-from-above>
```

### Log Storage

- **Location**: `~/.outlook-cli/outlook-cli.db`
- **Format**: SQLite (WAL mode for concurrent access)
- **Schema**: `operations` table with columns: `id`, `parent_id`, `account`, `command`, `operation`, `status`, `started_at`, `completed_at`, `duration_ms`, `request_summary`, `response_summary`, `error_message`, `error_stack`, `correlation_id`, `user`, `runtime`, `version`
- **Retention**: No automatic cleanup — the database grows over time. Delete the file to reset.

---

## Telemetry (`OUTLOOK_CLI_TELEMETRY=1`)

Optional in-memory telemetry with SQLite persistence. **Disabled by default** — no data is collected unless explicitly enabled. All data stays local (nothing is sent externally).

### Enable Telemetry

```bash
# Via environment variable
OUTLOOK_CLI_TELEMETRY=1 outlook-cli mail inbox

# Or set in config
outlook-cli config set telemetry true
```

### What Gets Collected

When enabled, telemetry records:

- **API call events**: endpoint, status code, response time, response size
- **Auth events**: token refresh, cache hits/misses, re-authentication
- **Process snapshots**: memory usage (RSS, heap), CPU time, event loop latency (sampled every 60 seconds)
- **Error events**: error type, message, stack trace

### Architecture

- **Ring buffer**: In-memory circular buffer of 1,000 events (newest overwrites oldest)
- **SQLite persistence**: If a database is available, events are flushed to disk every 5 seconds
- **Process snapshots**: Captured every 60 seconds for memory/CPU monitoring
- **No external transmission**: All data stays in `~/.outlook-cli/outlook-cli.db`

### Accessing Telemetry Data

Telemetry events are stored in the same SQLite database as operations logs. You can query them directly:

```bash
# Using sqlite3 CLI
sqlite3 ~/.outlook-cli/outlook-cli.db "SELECT * FROM telemetry ORDER BY timestamp DESC LIMIT 10"
```

---

## Doctor (`outlook-cli doctor`)

The `doctor` command runs a comprehensive health check of your outlook-cli setup. It validates everything from Node.js version to Graph API connectivity.

```bash
outlook-cli doctor
outlook-cli doctor --json
```

### Checks Performed

| Check | What It Validates |
|---|---|
| Node.js version | >= 20.0.0 |
| Config directory | `~/.outlook-cli/` exists and is writable |
| accounts.json | File is valid JSON and parseable |
| Account fields | Each account has required fields (alias, clientId, tenantId) |
| Token cache | Encrypted cache file exists and is decryptable |
| Token validity | Silent token refresh works (not expired) |
| Graph API | Microsoft Graph is reachable (`GET /me`) |
| Scopes | Required permissions are granted |
| Version | CLI version is not stale |

### Output

Each check reports ✅ (pass), ❌ (fail), or ⚠️ (warning) with a fix instruction if something is wrong:

```
outlook-cli doctor

  ✅ Node.js v20.11.0 (>= 20.0.0)
  ✅ Config directory exists and is writable
  ✅ accounts.json is valid
  ✅ Account "work" has required fields
  ✅ Token cache for "work" is decryptable
  ✅ Token refresh successful for "work"
  ✅ Graph API reachable (200 OK)
  ✅ Required scopes granted: Mail.Read, Mail.ReadWrite, ...
  ✅ Version 1.0.0 is current

  9/9 checks passed
```

If a check fails:

```
  ❌ Token cache for "work" is not decryptable
     Fix: Run `outlook-cli auth login --account work` to re-authenticate
```

---

## Troubleshooting Workflow

When something goes wrong, use these tools in order:

1. **`outlook-cli doctor`** — Quick health check. Catches common setup issues.
2. **`outlook-cli log search --status failed`** — Find recent errors with details.
3. **`--verbose` flag** — Add to any command for detailed output (token refresh, HTTP requests, retry attempts).
4. **`outlook-cli log search --correlation-id <id>`** — Trace a specific failed operation chain.
5. **`outlook-cli log summary`** — Spot patterns (high error rate, throttling, slow latency).
