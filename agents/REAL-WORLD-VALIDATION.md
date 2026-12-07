# Real-World Validation — outlook-cli

Unit tests with mocks are necessary but not sufficient. This document covers how to verify changes work against real Microsoft Graph APIs, real authentication flows, and real-world network conditions.

## Why This Matters

The user has repeatedly encountered problems that only appear in real-world usage:

- Login process hung after successful authentication (mocks don't test server shutdown)
- Network errors produced stack traces instead of helpful messages (mocks return clean errors)
- Lost authentication showed cryptic errors instead of re-login instructions
- Polling intervals that work fine in tests are unworkable for real agent integration
- Encryption interop bugs between Node.js and C# only appear with real cache files

**Rule**: If a change touches auth, network handling, encryption, or user-facing errors, validate with real Microsoft accounts — not just mocks.

## Setting Up for Real-World Testing

### Prerequisites

1. **A real Microsoft account** (personal @outlook.com works fine)
2. **An Azure App Registration** with the correct API permissions
3. **Both runtimes ready**:
   ```bash
   node bin\outlook-cli.js --version           # Node.js
   publish\win-x64\outlook-cli.exe --version   # NativeAOT
   ```

### Initial Auth Setup

```bash
# Authenticate with Node.js
node bin\outlook-cli.js auth login --account test

# Verify the token cache was created
dir %USERPROFILE%\.outlook-cli\cache-test.enc

# Now verify C# can read the same cache (interop test!)
publish\win-x64\outlook-cli.exe auth status --account test
```

If C# can show auth status using a cache encrypted by Node.js, encryption interop is working.

## Validation Scenarios

### 1. Authentication Lifecycle

```bash
# Login with Node.js (should open browser, complete, and exit cleanly)
node bin\outlook-cli.js auth login --account test

# Verify status with both runtimes
node bin\outlook-cli.js auth status --account test --json
publish\win-x64\outlook-cli.exe auth status --account test --json

# Test token refresh (tokens expire after 1 hour)
# Wait 1+ hour, then:
node bin\outlook-cli.js mail inbox --account test
# Should silently refresh — no re-login prompt

# Logout and verify
node bin\outlook-cli.js auth logout --account test
node bin\outlook-cli.js mail inbox --account test
# Should show: "No valid token for account test. Fix: Run outlook-cli auth login..."
```

**What to watch for:**
- Login should NOT hang after completing authentication
- Browser should open, user signs in, CLI exits promptly
- Device code flow (`--device-code`) should show clear instructions
- Logout + inbox should give a clear re-login message, not a crash

### 2. Network Error Handling

```bash
# Simulate no network (disconnect WiFi/Ethernet, then):
node bin\outlook-cli.js mail inbox --account test
# Should show: "Network error: Could not connect to graph.microsoft.com"
# NOT: "TypeError: fetch failed" or a stack trace

publish\win-x64\outlook-cli.exe mail inbox --account test
# C# should show similar: "Network error: ..." with action suggestion

# Simulate DNS failure (point graph.microsoft.com to 0.0.0.0 in hosts, then):
node bin\outlook-cli.js mail inbox --account test
# Should show DNS-specific message

# Re-enable network and verify recovery:
node bin\outlook-cli.js mail inbox --account test
# Should work normally
```

**What to watch for:**
- No raw `Error`, `TypeError`, `FetchError`, or `HttpRequestException` shown to user
- Error messages include what went wrong AND what to do about it
- Recovery after re-enabling network — no stuck state

### 3. Cross-Runtime Interoperability

```bash
# Encrypt with Node.js, decrypt with C#
node bin\outlook-cli.js auth login --account interop-test
publish\win-x64\outlook-cli.exe mail inbox --account interop-test
# Should work — C# reads cache encrypted by Node.js

# Encrypt with C#, decrypt with Node.js
publish\win-x64\outlook-cli.exe auth login --account interop-test2
node bin\outlook-cli.js mail inbox --account interop-test2
# Should work — Node.js reads cache encrypted by C#

# Verify account registry is shared
node bin\outlook-cli.js account list
publish\win-x64\outlook-cli.exe account list
# Both should show the same accounts
```

### 4. Command Output Parity

```bash
# Compare outputs side by side
node bin\outlook-cli.js mail inbox --account test --json > inbox-node.json
publish\win-x64\outlook-cli.exe mail inbox --account test --json > inbox-dotnet.json

# JSON structure should be identical (field names, nesting, types)
# Values will differ by timing (receivedDateTime changes between calls)

# Text format comparison
node bin\outlook-cli.js mail inbox --account test > inbox-node.txt
publish\win-x64\outlook-cli.exe mail inbox --account test > inbox-dotnet.txt
```

### 5. Watch Mode (All Three Modes)

```bash
# Poll mode (default) — verify delta queries work
node bin\outlook-cli.js watch --account test --interval 30 --jsonl

# Fast-poll mode — verify adaptive polling
node bin\outlook-cli.js watch --mode fast-poll --account test --interval 10 --jsonl
# Send yourself an email, watch for the event within ~5-10 seconds

# Webhook mode (requires cloudflared)
node bin\outlook-cli.js watch --mode webhook --account test --jsonl
# Send yourself an email, watch for the event within ~1-5 seconds

# C# fast-poll mode
publish\win-x64\outlook-cli.exe watch --mode fast-poll --account test --interval 10 --jsonl
```

**What to watch for:**
- Initial sync completes without errors
- Delta tokens persist across restarts (`~/.outlook-cli/delta-test.json`)
- New emails appear in the JSONL output
- Ctrl+C exits cleanly (no stuck process, no orphaned tunnel)
- Adaptive polling speeds up after detecting changes, slows during quiet periods

### 6. Error Recovery After Auth Expiry

```bash
# Force a stale token by manually corrupting the cache:
# (Or wait for natural expiry — refresh tokens last 90 days for personal accounts)

# Delete the cache file to simulate lost auth:
del %USERPROFILE%\.outlook-cli\cache-test.enc

node bin\outlook-cli.js mail inbox --account test
# Should show clear message about missing/expired auth with re-login instructions

publish\win-x64\outlook-cli.exe mail inbox --account test
# Same clear message from C#
```

### 7. Delegate Access

```bash
# If you have shared mailbox access:
node bin\outlook-cli.js mail inbox --as shared@example.com --account test
publish\win-x64\outlook-cli.exe mail inbox --as shared@example.com --account test

# Without access — should show 403 with clear message
node bin\outlook-cli.js mail inbox --as no-access@example.com --account test
```

## Detailed Test Scenarios with Expected Output

These scenarios show exact commands with the output format you should expect. Use these to verify that both the data and the presentation are correct. Run each command with both runtimes (Node.js and C# binary) to verify parity.

### Auth Commands

```bash
# Login — expected: browser opens, user authenticates, CLI prints success
node bin\outlook-cli.js auth login --account test
# Expected output:
# ✓ Logged in as user@outlook.com (account: test)
# Token cached at ~/.outlook-cli/cache-test.enc
# Process should exit within 2-3 seconds after browser auth completes

# Status — expected: shows account info and token expiry
node bin\outlook-cli.js auth status --account test --json
# Expected JSON structure:
# { "account": "test", "email": "user@outlook.com", "tokenExpiry": "2024-...", "scopes": ["Mail.Read", ...] }

# Status (text format) — expected: human-readable summary
node bin\outlook-cli.js auth status --account test
# Expected output:
# Account:  test
# Email:    user@outlook.com
# Status:   Authenticated
# Expires:  2024-01-15 10:30:00 (in 58 minutes)
# Scopes:   Mail.Read, Mail.Send, Calendars.Read, Contacts.Read

# Device code login — for headless environments (SSH, containers)
node bin\outlook-cli.js auth login --device-code --account test
# Expected: prints a URL and a code, user visits URL and enters code
# "To sign in, use a web browser to open https://microsoft.com/devicelogin and enter the code ABCDEFGH"
# Process polls for completion, then prints the same success message as browser login

# Logout — expected: removes token cache and confirms
node bin\outlook-cli.js auth logout --account test
# Expected output:
# ✓ Logged out of account: test
# Cache file removed: ~/.outlook-cli/cache-test.enc

# C# parity — all auth commands should produce identical output
publish\win-x64\outlook-cli.exe auth status --account test --json
# Expected: identical JSON structure to Node.js output above
```

### Mail Commands

```bash
# Inbox — expected: formatted table with subject, from, date
node bin\outlook-cli.js mail inbox --account test --top 3
# Expected output (text format):
# ID         From                Subject                          Date
# AAMk...    sender@example.com  Meeting notes                    2024-01-15 09:30
# AAMk...    boss@company.com    Q4 Review                       2024-01-15 08:15
# AAMk...    team@company.com    Sprint planning                 2024-01-14 16:45

# Inbox with JSON — expected: raw Graph API response with selected fields
node bin\outlook-cli.js mail inbox --account test --top 3 --json
# Expected: JSON array with id, subject, from, receivedDateTime, isRead, importance fields

# Inbox with --unread — expected: only unread messages
node bin\outlook-cli.js mail inbox --account test --unread --top 5
# Expected: same table format, but only messages with isRead=false

# Inbox from a specific folder
node bin\outlook-cli.js mail inbox --account test --folder "Sent Items" --top 3
# Expected: messages from Sent Items folder (note: "Sent Items" needs quotes)

# Read — expected: full message header + body
node bin\outlook-cli.js mail read AAMkAG... --account test
# Expected:
# From:    sender@example.com
# To:      user@outlook.com
# Subject: Meeting notes
# Date:    2024-01-15 09:30
#
# Here are the notes from today's meeting...

# Read with --html — expected: raw HTML body output
node bin\outlook-cli.js mail read AAMkAG... --account test --html
# Expected: raw HTML content (useful for piping to a file or browser)

# Search — expected: filtered results matching the query
node bin\outlook-cli.js mail search "quarterly report" --account test --top 5
# Expected: same table format as inbox, filtered to matching messages
# Graph API uses KQL (Keyword Query Language) for search

# Folders — expected: list of all mail folders
node bin\outlook-cli.js mail folders --account test
# Expected:
# Name                 Unread  Total
# Inbox                12      847
# Sent Items           0       234
# Drafts               3       3
# Deleted Items        0       156

# Draft + send — expected: two-step message creation
node bin\outlook-cli.js mail draft --to "colleague@example.com" --subject "Test" --body "Hello" --account test
# Expected: "Draft created: AAMkAG..."
node bin\outlook-cli.js mail send AAMkAG... --account test
# Expected: "Message sent successfully"

# Draft with --send — expected: create and send in one step
node bin\outlook-cli.js mail draft --to "colleague@example.com" --subject "Test" --body "Hello" --send --account test
# Expected: "Message sent successfully"

# Move — expected: message moved to target folder
node bin\outlook-cli.js mail move AAMkAG... --folder "Archive" --account test
# Expected: "Message moved to Archive"
```

### Calendar Commands

```bash
# Today — expected: today's events with times and locations
node bin\outlook-cli.js calendar today --account test
# Expected output:
# Time          Subject                    Location
# 09:00-09:30   Stand-up                  Teams
# 14:00-15:00   Design Review             Conference Room B
# (no events message if calendar is empty for today)

# Week — expected: events grouped by day for the current week
node bin\outlook-cli.js calendar week --account test
# Expected: events grouped under date headers (Mon, Tue, etc.)
# ── Monday, January 15 ──
# 09:00-09:30   Stand-up                  Teams
# ── Tuesday, January 16 ──
# 10:00-11:00   1:1 with Manager          Office

# Range — expected: events within a custom date range
node bin\outlook-cli.js calendar range --start 2024-01-15 --end 2024-01-20 --account test
# Expected: same grouped format as week, for the specified range

# View — expected: detailed view of a single event
node bin\outlook-cli.js calendar view AAMkAG... --account test
# Expected: full event details including attendees, body, recurrence

# List calendars — expected: all calendars in the account
node bin\outlook-cli.js calendar list-calendars --account test
# Expected:
# Name                 Owner           Color
# Calendar             user@outlook.com Blue
# Work                 user@outlook.com Green

# Create — expected: new event created
node bin\outlook-cli.js calendar create --subject "Team Lunch" --start "2024-01-20 12:00" --end "2024-01-20 13:00" --account test
# Expected: "Event created: AAMkAG..."
```

### Contacts Commands

```bash
# Search — expected: matching contacts with email addresses
node bin\outlook-cli.js contacts search "john" --account test
# Expected output:
# Name               Email
# John Smith         john.smith@company.com
# John Doe           jdoe@example.com
# Note: work accounts search the organization directory; personal accounts search contacts only

# Alias management — expected: local name-to-email mapping
node bin\outlook-cli.js contacts alias set jsmith john.smith@company.com
# Expected: "Alias set: jsmith → john.smith@company.com"

node bin\outlook-cli.js contacts alias list
# Expected:
# Alias     Email
# jsmith    john.smith@company.com
# boss      manager@company.com

# Using aliases in other commands
node bin\outlook-cli.js mail draft --to jsmith --subject "Hello" --body "Hi John" --account test
# Expected: resolves jsmith to john.smith@company.com and creates draft
```

### Cross-Runtime Parity Checks

For every command above, run the same command with the C# binary and verify the output matches:

```bash
# Side-by-side JSON comparison
node bin\outlook-cli.js mail inbox --account test --top 3 --json > node-output.json
publish\win-x64\outlook-cli.exe mail inbox --account test --top 3 --json > dotnet-output.json
# JSON structure (field names, nesting) should be identical
# Values may differ slightly due to timing (receivedDateTime between requests)

# Side-by-side text comparison
node bin\outlook-cli.js calendar today --account test > node-calendar.txt
publish\win-x64\outlook-cli.exe calendar today --account test > dotnet-calendar.txt
# Table layout, column widths, and date formatting should match
```

## Personal vs Work Account Differences

Understanding the differences between personal Microsoft accounts and work/school accounts is critical for testing and for interpreting errors correctly.

### Token Format

- **Work/school accounts** (Azure AD / Entra ID): Return JWT access tokens with a `scp` claim containing granted scopes. The token validator in `src/node/security/token-validator.js` can decode and verify scopes directly from the JWT payload.
- **Personal Microsoft accounts** (@outlook.com, @hotmail.com): Return opaque access tokens (not JWT format). The token validator falls back to checking scopes from the MSAL result object's `scopes` array only. Attempting to decode the token as JWT will fail — this is expected and handled gracefully by `validateTokenScopes()`.

### Tenant ID

- **Work accounts**: Use a specific tenant ID (GUID) like `11111111-2222-3333-4444-555555555555`. Set with `--tenant <guid>` during login or account setup.
- **Personal accounts**: Use the special tenant `consumers`. The CLI sets this automatically when no tenant is specified and login redirects to the consumer endpoint.
- **Multi-tenant apps**: Use `common` tenant, which allows both account types. This is the default if no tenant is configured in `accounts.json`.

### Permission Model

- **Work accounts**: Scopes are granted by admin consent (organization-wide) or user consent (individual). Admin may restrict which scopes users can consent to. The `accounts.json` permission system (`allowed_scopes`, `forbidden_scopes`, `+`/`-` modifiers) applies on top of Azure AD consent.
- **Personal accounts**: User directly consents to all requested scopes. No admin consent concept. Some Graph API endpoints (e.g., organizational contacts, shared mailboxes) are not available. The `forbidden_scopes` list in `accounts.json` still applies — `Mail.ReadWrite.All` is always forbidden regardless of account type.

### API Differences

- **Shared/delegate mailboxes** (`--as` flag): Only available with work accounts. The `GraphClient.userPath` returns `/users/{email}` for delegate access. Personal accounts will return 403 Forbidden from the Graph API.
- **Calendar view**: Works the same for both, but personal accounts may have different timezone handling. Always test with `--json` to verify timezone offsets.
- **People API** (contacts search): Returns different result sets — work accounts include the organization directory via the `/people` endpoint, personal accounts only return the user's `/contacts` folder.
- **Delta queries** (watch mode): Both account types support delta queries for mail, but the delta token format and expiration may differ. Delta tokens for personal accounts tend to expire faster.

### Implications for Testing

- Always test with both account types if possible. Many bugs only manifest with one type.
- Token validation code in `src/node/security/token-validator.js` must handle both JWT and opaque tokens — the `isPersonalAccount` check determines the validation path.
- Error messages should be helpful for both account types. Don't assume JWT structure in error output — a message like "Invalid scope in token: undefined" means the code tried to read `scp` from an opaque token.
- The `send_to` whitelist in `accounts.json` works identically for both account types — it restricts recipients at the CLI level before the API call is made.
- Cross-runtime tests (Node.js ↔ C#) should be run with both account types, since the encrypted cache format is the same but token content differs.

## Quick Smoke Test (2 Minutes)

If you don't have time for full validation, run this minimum set:

```bash
# Both runtimes show version
node bin\outlook-cli.js --version
publish\win-x64\outlook-cli.exe --version

# Auth status (requires prior login)
node bin\outlook-cli.js auth status --account test
publish\win-x64\outlook-cli.exe auth status --account test

# Read inbox (tests full request path: auth → token → Graph API → output)
node bin\outlook-cli.js mail inbox --account test --top 5
publish\win-x64\outlook-cli.exe mail inbox --account test --top 5

# Error case: invalid account
node bin\outlook-cli.js mail inbox --account nonexistent
publish\win-x64\outlook-cli.exe mail inbox --account nonexistent
# Both should show account-not-found error with suggestion
```

## Debugging Real-World Failures

### Verbose Mode

Add `--verbose` to any command for detailed output:

```bash
node bin\outlook-cli.js mail inbox --account test --verbose
```

This shows:
- Token acquisition details (cache hit vs refresh)
- HTTP request URLs
- Response status codes
- Retry attempts

### Environment Variables

```bash
# Enable MSAL debug logging
AZURE_LOG_LEVEL=verbose node bin\outlook-cli.js auth login

# Enable telemetry (in-memory + SQLite)
OUTLOOK_CLI_TELEMETRY=1 node bin\outlook-cli.js mail inbox --account test

# Override token cache passphrase
OUTLOOK_CLI_PASSPHRASE=debug-passphrase node bin\outlook-cli.js auth login
```

### Common Real-World Failures and Causes

| Symptom | Likely Cause | Fix |
|---|---|---|
| Login hangs after auth | Server keep-alive not closed | Use `closeAllConnections()` on server |
| "fetch failed" with no details | Network error not caught | Wrap fetch in try/catch with NetworkError |
| "Cannot read property of undefined" | Token result assumed non-null | Check `result` before accessing `.accessToken` |
| C# can't decrypt Node.js cache | IV size mismatch (16 vs 12) | Use 12-byte IV for AES-GCM |
| C# hostname differs from Node.js | `Environment.MachineName` uppercases | Use `Dns.GetHostName()` instead |
| JSON parse error in C# | Missing type in JsonContext | Register type in `OutlookCliJsonContext.cs` |
| Binary works, published binary crashes | Stale binary — not republished | Run `dotnet publish` after code changes |

## What Real-World Testing Catches That Mocks Don't

Mock-based unit tests are essential for fast iteration and CI, but they systematically miss certain classes of bugs. Every example below is drawn from real outlook-cli development experience.

### Login Flow Hang (setTimeout Not Cleared)

- **What happened**: After successful browser authentication, the CLI hung indefinitely instead of exiting. The user had to Ctrl+C out of the process.
- **Root cause**: The local HTTP server started by `src/node/auth/msal-client.js` for the OAuth redirect callback had keep-alive connections. Even after receiving the auth code and shutting down the server with `server.close()`, active keep-alive connections prevented the Node.js event loop from exiting.
- **Fix**: Call `server.closeAllConnections()` after `server.close()` to forcibly terminate keep-alive connections, allowing the event loop to drain and the process to exit.
- **Why mocks missed it**: Mock tests in `test/node/auth/` never start a real HTTP server. They stub the MSAL `acquireTokenInteractive` method, which returns a mocked token result immediately. The test completes cleanly because there are no real TCP connections to keep the event loop alive.

### HTML Error Pages from Graph API

- **What happened**: When the Graph API returned a 503 Service Unavailable during an outage, the response body was an HTML error page (not JSON). The `response.json()` call in `src/node/graph/client.js` threw an unhandled `SyntaxError`, showing the user a raw stack trace instead of a helpful error message.
- **Root cause**: The `GraphClient` called `response.json()` without first checking the `content-type` header. Microsoft Graph sometimes returns HTML error pages during outages or when intermediate proxies intercept the request.
- **Fix**: Check the `content-type` header before parsing. If not `application/json`, treat the response body as a text error message and throw a descriptive error like "Graph API returned non-JSON response (503): Service Unavailable".
- **Why mocks missed it**: Mock responses in `test/node/graph/` always return well-structured JSON error objects matching the Graph API error schema (`{ error: { code: "ServiceUnavailable", message: "..." } }`). Real API responses during outages are unpredictable — they can be HTML, empty, or truncated.

### Encrypted Cache Files That Decrypt Differently Cross-Platform

- **What happened**: A token cache encrypted by Node.js on Windows couldn't be decrypted by the C# implementation on the same machine. The C# side logged "Decryption failed, starting with empty cache" and the user had to re-authenticate.
- **Root cause**: The auto-derived passphrase (used when `OUTLOOK_CLI_PASSPHRASE` is not set) incorporates the machine hostname. Node.js `os.hostname()` returns the hostname in its original case (e.g., `MyWorkstation`), while C# `Environment.MachineName` returns it in UPPERCASE (`MYWORKSTATION`). The different passphrases produced different PBKDF2-derived encryption keys, making cross-runtime decryption impossible.
- **Fix**: The C# implementation switched from `Environment.MachineName` to `Dns.GetHostName()`, which preserves the original case and matches Node.js `os.hostname()` behavior. This is implemented in the crypto module of `src/dotnet/`.
- **Why mocks missed it**: Crypto tests in `test/node/security/crypto.test.js` and the C# test suite both use hardcoded passphrases like `"test-passphrase"`. The hostname derivation logic in the passphrase generation path is never exercised by mocks, so the case mismatch was invisible.

### Keep-Alive Connections Preventing server.close()

- **What happened**: In watch mode with webhooks (`--mode webhook`), stopping the watcher with Ctrl+C left the HTTP server running. The process wouldn't exit, requiring a force-kill (`taskkill /F` on Windows, `kill -9` on Linux).
- **Root cause**: Same fundamental issue as the login flow hang. HTTP/1.1 connections default to keep-alive. The `server.close()` call in the shutdown handler stops accepting new connections but waits for existing connections to close naturally, which can take minutes depending on the client's keep-alive timeout.
- **Fix**: Track active connections with `server.on('connection', socket => sockets.add(socket))` and destroy them all in the shutdown handler: `sockets.forEach(s => s.destroy())`. This ensures the server fully shuts down within seconds of Ctrl+C.
- **Why mocks missed it**: Webhook tests in `test/node/` mock the HTTP server entirely. They test the event processing logic (delta query → parse changes → execute actions) but never create real TCP connections. The mock server's `close()` completes instantly because there are no connections to wait for.

### Rate Limiting (429) with Retry-After Header

- **What happened**: During heavy inbox pagination (e.g., `mail inbox --top 500` which requires multiple Graph API requests), the Graph API returned 429 Too Many Requests. The initial retry implementation retried immediately, causing more 429 responses in a cascade that eventually exhausted all retry attempts.
- **Root cause**: The `Retry-After` header sent by Microsoft Graph wasn't being read. The retry logic in `src/node/graph/client.js` used a fixed 1-second delay between retries instead of respecting the server's requested wait time (typically 5-30 seconds for Graph API throttling).
- **Fix**: Parse the `Retry-After` header — it can be either a number of seconds (`Retry-After: 10`) or an HTTP-date (`Retry-After: Thu, 01 Jan 2024 00:00:10 GMT`). The `GraphClient` now reads the header and waits the specified duration before retrying.
- **Why mocks missed it**: Mock tests in `test/node/graph/` do test the 429 retry path — they return a 429 with a `Retry-After: 1` header and verify the retry happens. But vitest's fake timers (`vi.useFakeTimers()`) make `setTimeout` resolve instantly. The test passed, but the actual header parsing code had a bug: it read `headers['retry-after']` (lowercase) while the mock set `headers['Retry-After']` (title case). Real Graph API responses use title case, and the `Headers` object in Node.js `fetch` normalizes to lowercase — a mismatch the mock never exposed.

## Bridge Provider Real-World Validation

The COM Bridge is an additional trust boundary that requires its own validation matrix. Bridge bugs are especially dangerous because they involve direct Outlook COM automation in a production mailbox.

### Prerequisites

1. **Bridge running**: `outlook-bridge.exe` started on a machine with Outlook Desktop (classic)
2. **Bridge configured**: `bridge.json` with correct accounts, storeId mapping, and shared secret
3. **CLI configured**: Account with `provider: "bridge"`, matching `bridgeUrl` and `bridgeSecret`

### Validation Scenarios

#### 1. Bridge Health and Connectivity

```bash
# Verify bridge is running and Outlook is connected
curl http://localhost:8465/health
# Expected: { "status": "ok", "outlook": "connected", "email": "user@example.com" }

# Verify CLI can reach bridge
outlook-cli account list --json
# Bridge accounts should show status: "online" (not "not yet authenticated")
```

#### 2. Cross-Provider Parity

Run the same commands against both Graph API and COM Bridge. Output should be structurally identical:

```bash
# Graph API
outlook-cli mail inbox --account graph-account --json > inbox-graph.json

# COM Bridge  
outlook-cli mail inbox --account bridge-account --json > inbox-bridge.json

# Compare: same fields, same structure (values will differ by account)
```

**Known differences** (expected, not bugs):
- Message IDs: Graph uses long base64 IDs, COM uses EntryIDs (shorter hex)
- Timestamps: Graph returns UTC ISO 8601, COM returns local time
- Body content: Graph returns sanitized HTML, COM returns raw Outlook HTML

#### 3. Bridge Startup Edge Cases

Test these before deploying to production:

```powershell
# --help should NOT start the bridge (pitfall #46)
.\outlook-bridge.exe --help

# Port conflict should show friendly message (pitfall #47)
# Start one bridge, then start another on same port
.\outlook-bridge.exe
# In another terminal:
.\outlook-bridge.exe
# Expected: "Port 8465 is already in use" (not a stack trace)

# Outlook not running
# Close Outlook, then:
.\outlook-bridge.exe
# Expected: "Cannot connect to Outlook. Ensure Outlook Desktop (classic) is running."
```

#### 4. Bridge Security Verification

```bash
# Correct secret → success
curl -H "Authorization: HMAC $(generate-hmac)" http://localhost:8465/api/mail/inbox
# Expected: 200 with mail data

# Wrong secret → 401 (not 500, not stack trace)
curl -H "Authorization: HMAC wrong:nonce:sig" http://localhost:8465/api/mail/inbox
# Expected: 401 { "error": "Authentication failed" }

# Read-only mode → 403 on writes
# Configure bridge with accessMode: "read-only", then:
curl -X POST http://localhost:8465/api/mail/draft -d '{"subject":"test"}'
# Expected: 403 { "error": "Write operations disabled in read-only mode" }
```

#### 5. Multi-Store Routing (pitfall #56)

If the bridge machine has multiple Outlook accounts or PST files:

```bash
# List available stores
curl http://localhost:8465/api/stores
# Expected: list of store names and IDs

# Verify correct store is used for each account
outlook-cli mail inbox --account bridge-acct1 --json | jq '.messages[0].id'
# Verify the message exists in the expected mailbox, not the default store
```
