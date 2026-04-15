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
