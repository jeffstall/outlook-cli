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

Both the Node.js and C# implementations write to the same database file, using the `runtime` column to distinguish entries. The `version` column records which CLI version produced each entry, which helps when diagnosing issues after an upgrade.

### Advanced Log Queries with SQLite

For analysis beyond what `log search` and `log summary` provide, you can query the database directly:

```bash
# Find all operations that took longer than 5 seconds
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT started_at, command, duration_ms FROM operations WHERE duration_ms > 5000 ORDER BY duration_ms DESC LIMIT 20"

# Count errors by command type in the last 30 days
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT command, COUNT(*) as errors FROM operations WHERE status='failed' AND started_at >= date('now','-30 days') GROUP BY command ORDER BY errors DESC"

# Find throttled requests (429 responses) with timestamps
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT started_at, account, command, error_message FROM operations WHERE error_message LIKE '%429%' OR error_message LIKE '%throttl%' ORDER BY started_at DESC"

# Compare Node.js vs C# usage
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT runtime, COUNT(*) as ops, AVG(duration_ms) as avg_ms FROM operations GROUP BY runtime"

# Find orphaned operations (started but never completed/failed)
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT id, started_at, command FROM operations WHERE status='started' AND started_at < datetime('now','-1 hour')"
```

### Example Log Output

When you run `outlook-cli log search`, you see a formatted table like this:

```
Started              Account                Command            Status     Duration   Correlation
────────────────────────────────────────────────────────────────────────────────────────────────────
2026-04-15 14:23:01  ac-jstall-ms           mail inbox         completed  342ms      a1b2c3d4e5
2026-04-15 14:22:45  ac-jstall-ms           auth status        completed  128ms      f6g7h8i9j0
2026-04-15 14:20:12  ac-jstall-ms           mail search        completed  567ms      k1l2m3n4o5
2026-04-15 14:18:30  ac-jstall-ms           mail read          completed  234ms      p6q7r8s9t0

4 operation(s)
```

The `log summary` command gives an aggregate view:

```
  outlook-cli operations summary
  Period: last 7 day(s) (since 2026-04-08)
  ────────────────────────────────────────────

  Total operations:    47
  Errors:              2 (4.3%)
  Avg latency:         312ms
  Throttle events:     0

  Operations per day:
    2026-04-08  3     ██
    2026-04-09  8     ████
    2026-04-10  12    ██████
    2026-04-11  6     ███
    2026-04-14  10    █████
    2026-04-15  8     ████

  Top commands:
    mail inbox                    18
    mail read                     12
    mail search                   8
    auth status                   5
    calendar today                4

  Per-account breakdown:
    Account                   Total    Errors   Avg ms
    ───────────────────────────────────────────────────
    ac-jstall-ms              42       2        298
    work-account              5        0        412
```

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

The telemetry subsystem (implemented in `src/node/telemetry/collector.js`) uses a lightweight design optimized for minimal overhead when enabled:

- **Ring buffer**: In-memory circular buffer of 1,000 events. When the buffer is full, the oldest event is overwritten by the newest. This prevents unbounded memory growth regardless of how long the CLI runs. For watch mode running continuously, this means you always have the last ~1,000 events available for inspection.
- **SQLite persistence**: If the database is available, events are flushed to disk every 5 seconds in a batch insert. This amortizes I/O overhead — individual API calls don't trigger a write.
- **Process snapshots**: Captured every 60 seconds via `process.memoryUsage()` and `process.cpuUsage()`. These snapshots are useful for detecting memory leaks in long-running watch mode, showing RSS growth, heap used/total, and event loop latency.
- **No external transmission**: All data stays in `~/.outlook-cli/outlook-cli.db`. Nothing is sent to Microsoft, the CLI developer, or any third party.

### Querying Telemetry Data

Telemetry events are stored alongside operations logs in the same SQLite database. For advanced analysis:

```bash
# Recent API call performance
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT timestamp, endpoint, status_code, response_time_ms FROM telemetry WHERE type='api_call' ORDER BY timestamp DESC LIMIT 20"

# Memory usage over time (for watch mode leak detection)
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT timestamp, json_extract(data, '$.rss') / 1048576 as rss_mb FROM telemetry WHERE type='process_snapshot' ORDER BY timestamp"

# Error event details
sqlite3 ~/.outlook-cli/outlook-cli.db \
  "SELECT timestamp, json_extract(data, '$.type') as error_type, json_extract(data, '$.message') as msg FROM telemetry WHERE type='error' ORDER BY timestamp DESC"
```

---

## Doctor (`outlook-cli doctor`)

The `doctor` command runs a comprehensive health check of your outlook-cli setup. It validates everything from runtime version to Graph API connectivity, reporting clear pass/fail/warning status for each check. This is the first command to run when something isn't working — it catches 90% of setup issues.

Both the Node.js and C# implementations have `doctor` commands, though they check slightly different things:
- **Node.js**: Checks Node.js version, config files, token caches, Graph API reachability, scopes
- **C# (NativeAOT)**: Checks CLR version, config directory, database, accounts, token caches

```bash
# Node.js doctor (full checks including Graph API)
outlook-cli doctor
outlook-cli doctor --json

# C# doctor (system health overview)
.\outlook-cli.exe doctor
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

When something goes wrong, use these tools in order. Each level provides more detail than the previous:

1. **`outlook-cli doctor`** — Quick health check (takes ~2 seconds). Catches common setup issues like missing config, expired tokens, or unreachable Graph API. Start here.

2. **`outlook-cli log search --status failed`** — Find recent errors with full context. Each failed operation includes the error message, stack trace (if available), and the exact command that failed. Look at the most recent failures first:
   ```bash
   outlook-cli log search --status failed --limit 5
   ```

3. **`--verbose` flag** — Add to any command for detailed output. This shows token refresh attempts, HTTP request/response details, retry logic, and timing information. Extremely useful for auth and network issues:
   ```bash
   outlook-cli mail inbox --verbose
   ```

4. **`outlook-cli log search --correlation-id <id>`** — Trace a specific failed operation chain. Multi-step operations (e.g., watch mode doing delta queries that trigger message fetches) share a correlation ID, so you can see the full chain of calls that led to a failure:
   ```bash
   # First find the correlation ID from a failed operation
   outlook-cli log search --status failed --limit 1 --json | grep correlationId
   # Then trace the full chain
   outlook-cli log search --correlation-id a1b2c3d4-e5f6-7890-abcd-ef1234567890
   ```

5. **`outlook-cli log summary`** — Step back and look at patterns. A high error rate (>5%) or frequent throttle events suggest systemic issues rather than one-off failures. Throttle events mean Microsoft Graph is rate-limiting your requests — consider reducing polling frequency or staggering multi-account operations:
   ```bash
   outlook-cli log summary --days 30
   ```

6. **Direct SQLite queries** — For the deepest analysis, query the database directly (see "Advanced Log Queries" section above). This is useful for correlating timing patterns, finding slow operations, or building custom reports.

### Common Diagnostic Scenarios

| Symptom | First Check | Likely Cause |
|---|---|---|
| "No valid token" error | `doctor` | Token expired or cache corrupted — run `auth login` |
| "Network error" or timeout | `--verbose` | DNS failure, proxy issues, or Graph API outage |
| Commands suddenly slow | `log summary` | Throttling (429s) — reduce polling frequency |
| Watch mode stops updating | `log search --operation delta` | Delta token expired — restart watch |
| "messageId is required" | Check your shell | PowerShell `#` comment issue — use bare numbers |
| Config value not taking effect | Check config resolution | `config.json` overrides env vars (see [self-hosting.md](self-hosting.md)) |
