# Troubleshooting

Common issues, their causes, and how to fix them.

---

## Table of Contents

1. [Stale Binary (Version Mismatch)](#stale-binary-version-mismatch)
2. [Token Expired / Authentication Issues](#token-expired--authentication-issues)
3. [Schema Mismatch in Config Files](#schema-mismatch-in-config-files)
4. [Rate Limiting / Throttling by Graph API](#rate-limiting--throttling-by-graph-api)
5. [SQLite Database Locks](#sqlite-database-locks)
6. [Crypto / Cache Decryption Errors](#crypto--cache-decryption-errors)
7. [NativeAOT Binary Not Finding Configs](#nativeaot-binary-not-finding-configs)
8. [Permission Errors (Mail.Send Not Granted)](#permission-errors-mailsend-not-granted)
9. [Delta Token Expired During Watch Mode](#delta-token-expired-during-watch-mode)
10. [COM Bridge Connection Issues](#com-bridge-connection-issues)

---

## Stale Binary (Version Mismatch)

### Symptom

The Node.js version and the .NET NativeAOT binary produce different output, accept different flags, or one crashes while the other works. Error messages may reference options that don't exist in the version you're running.

### Cause

The NativeAOT binary in `publish/` was compiled from an older version of the source code. Since the binary is self-contained, it doesn't automatically update when you `git pull` or `npm install`.

### Fix

Rebuild the .NET binary after pulling updates:

```bash
# Rebuild for your platform
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64

# Or rebuild all platforms at once
./build.ps1 dotnet -Publish -Runtime all
```

Check the version of both implementations:

```bash
# Node.js
node bin/outlook-cli.js --version

# .NET binary
outlook-cli.exe --version
```

If the versions differ, rebuild the .NET binary.

---

## Token Expired / Authentication Issues

### Symptom

Commands fail with errors like:
- `"No valid token"` or `"Token acquisition failed"`
- `"AADSTS700082: The refresh token has expired due to inactivity"`
- `"InteractionRequired"` — MSAL cannot silently acquire a token
- `401 Unauthorized` from Graph API

### Cause

- **Access tokens** expire after ~1 hour. Normally, MSAL refreshes them silently using the stored refresh token.
- **Refresh tokens** expire after ~90 days of inactivity. If you haven't used outlook-cli for 90+ days, the refresh token is invalid.
- **Conditional access policies** (work/school accounts) may revoke tokens if device compliance changes.

### Fix

Re-authenticate the affected account:

```bash
# Logout + login to force a fresh token
outlook-cli auth logout --account work
outlook-cli auth login --account work

# On headless servers, use device code flow
outlook-cli auth login --account work --device-code

# Check token status
outlook-cli auth status --account work
```

If tokens keep expiring quickly, verify that `offline_access` is in the allowed permissions list in your Azure App Registration and in `accounts.json`.

---

## Schema Mismatch in Config Files

### Symptom

- `"Unexpected property"` or `"Missing required field"` errors on startup
- Commands fail immediately without reaching the Graph API
- After an upgrade, previously working config files cause errors

### Cause

The structure of `accounts.json`, `aliases.json`, or watch config files changed between versions. The old file doesn't match the schema the new code expects.

### Fix

1. **Check the expected schema** in the docs:
   - `accounts.json` — see [architecture.md](architecture.md) and the `accounts.json` section
   - Watch config — see [WATCH-MODE.md](WATCH-MODE.md)

2. **Back up and update** your config:

   ```bash
   # Back up
   cp ~/.outlook-cli/accounts.json ~/.outlook-cli/accounts.json.bak

   # Re-add accounts (regenerates the file)
   outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant YOUR_TENANT
   outlook-cli auth login --account work
   ```

3. **Run with `--verbose`** to see exactly which field is causing the error:

   ```bash
   outlook-cli mail inbox --verbose
   ```

---

## Rate Limiting / Throttling by Graph API

### Symptom

- `429 Too Many Requests` responses from the Graph API
- `"Retry-After: N"` headers in verbose output
- Commands intermittently fail, then succeed minutes later
- Watch mode logs throttling warnings

### Cause

Microsoft Graph enforces per-user and per-app rate limits. Common triggers:
- Watch mode polling too frequently (interval below 30 seconds)
- Multiple concurrent CLI invocations hitting the same mailbox
- Batch scripts running many commands in a tight loop

### Fix

1. **Increase the watch interval** — 60 seconds (default) is safe; 30 seconds is the minimum:

   ```bash
   outlook-cli watch --interval 60
   ```

2. **Add delays in scripts** that run multiple commands:

   ```bash
   # PowerShell — add a pause between batch operations
   Get-Content messageIds.txt | ForEach-Object {
       outlook-cli mail mark-read $_ --yes
       Start-Sleep -Seconds 2
   }
   ```

3. **Spread load across time** — if running watch for multiple accounts, stagger the start times.

4. **Check verbose output** for the `Retry-After` header value — that tells you how long to wait:

   ```bash
   outlook-cli mail inbox --verbose 2>&1 | Select-String "Retry-After"
   ```

---

## SQLite Database Locks

### Symptom

- `"database is locked"` errors when running multiple CLI commands simultaneously
- Operations log writes fail silently
- Watch mode cannot write to `operations.db`

### Cause

SQLite uses file-level locking. If two processes try to write to `~/.outlook-cli/operations.db` at the same time (e.g., watch mode + a manual CLI command), one will get a lock error.

### Fix

1. **Retry automatically** — outlook-cli has built-in retry logic with a short timeout. Transient lock errors usually resolve on their own.

2. **Check for stuck processes** — a crashed CLI process may hold a lock:

   ```powershell
   # Windows — find outlook-cli processes
   Get-Process | Where-Object { $_.ProcessName -match "outlook-cli" -or $_.CommandLine -match "outlook-cli" }

   # Kill a specific process by PID
   Stop-Process -Id <PID>
   ```

   ```bash
   # Linux/macOS
   ps aux | grep outlook-cli
   kill <PID>
   ```

3. **Delete the WAL file** if the database is in a bad state:

   ```bash
   # Stop all outlook-cli processes first
   rm ~/.outlook-cli/operations.db-wal
   rm ~/.outlook-cli/operations.db-shm
   ```

4. **Avoid concurrent writes** — if you run watch mode, it will handle operations logging. Don't run a second watch process on the same account.

---

## Crypto / Cache Decryption Errors

### Symptom

- `"Could not decrypt token cache"` or `"Decryption failed"` errors
- `"bad decrypt"` or `"unsupported state"` from the crypto layer
- Authentication works on one machine but fails on another with the same `~/.outlook-cli/` directory

### Cause

The token cache (`token-cache-<account>.bin`) is encrypted with AES-256-GCM. The encryption passphrase is either:

1. **`OUTLOOK_CLI_PASSPHRASE`** environment variable (if set), or
2. **Machine-derived**: `username@hostname:account-alias`

If any of these change, decryption fails:
- Moved `~/.outlook-cli/` to a different machine (different hostname)
- Changed your OS username or hostname
- Username case changed (e.g., `JSmith` vs `jsmith` — common on Windows after OS upgrades)
- Running in a container without setting `OUTLOOK_CLI_PASSPHRASE`
- Different user running the same binary on a shared machine

### Fix

1. **Set an explicit passphrase** (recommended for portability and containers):

   ```bash
   # Set the environment variable permanently
   # PowerShell (Windows):
   [Environment]::SetEnvironmentVariable("OUTLOOK_CLI_PASSPHRASE", "your-secure-passphrase", "User")

   # bash (Linux/macOS) — add to ~/.bashrc or ~/.zshrc:
   export OUTLOOK_CLI_PASSPHRASE="your-secure-passphrase"
   ```

2. **Re-authenticate** if the passphrase has changed:

   ```bash
   outlook-cli auth logout --account work
   outlook-cli auth login --account work
   ```

3. **Check username case** (Windows):

   ```powershell
   # See what username the system reports
   whoami
   # Compare with what outlook-cli uses
   outlook-cli auth status --verbose
   ```

4. **In containers**, always set `OUTLOOK_CLI_PASSPHRASE` in the environment configuration:

   ```yaml
   environment:
     OUTLOOK_CLI_PASSPHRASE: "consistent-passphrase-across-restarts"
   ```

---

## NativeAOT Binary Not Finding Configs

### Symptom

- The .NET binary acts like a fresh install (no accounts, no tokens) while Node.js works fine
- `"No accounts configured"` even though `~/.outlook-cli/accounts.json` exists
- Binary works from one directory but not another

### Cause

The NativeAOT binary resolves `~` (home directory) differently depending on:
- **Which user** runs the binary (each user has their own `~/.outlook-cli/`)
- **Environment variables** — `HOME` (Linux/macOS) or `USERPROFILE` (Windows) override the default
- **Elevated execution** — running as admin/root may change the home directory

### Fix

1. **Verify the home directory** the binary is using:

   ```bash
   outlook-cli auth status --verbose
   # Look for "Config directory:" in the verbose output
   ```

2. **Check environment variables**:

   ```powershell
   # Windows
   echo $env:USERPROFILE
   # Should be: C:\Users\yourname

   # Linux/macOS
   echo $HOME
   ```

3. **Don't run as admin/root** unless necessary — it changes the home directory and breaks config discovery.

4. **Verify the config files exist** in the expected location:

   ```powershell
   # Windows
   Get-ChildItem "$env:USERPROFILE\.outlook-cli"

   # Linux/macOS
   ls -la ~/.outlook-cli/
   ```

---

## Permission Errors (Mail.Send Not Granted)

### Symptom

- `"Insufficient privileges"` or `403 Forbidden` when trying to send email
- `"Mail.Send scope not found in token"` — the CLI rejects the operation
- Drafts work fine, but `mail send` fails

### Cause

Sending email requires explicit permission at multiple levels:

1. **Azure App Registration** must include `Mail.Send` as a delegated permission
2. **User must consent** to the `Mail.Send` permission during login
3. **`accounts.json`** must allow `Mail.Send` for the account (it may be in the `forbidden` list by default)

### Fix

1. **Add `Mail.Send` to the Azure App Registration**:
   - Go to [Azure Portal](https://portal.azure.com) → App Registrations → your app → API Permissions
   - Add `Mail.Send` (Delegated) under Microsoft Graph
   - If using a work account, an admin may need to grant consent

2. **Update `accounts.json`** to allow sending for the specific account:

   ```json
   {
     "defaults": {
       "permissions": {
         "forbidden": ["Mail.Send"]
       }
     },
     "accounts": {
       "work": {
         "clientId": "...",
         "permissions": {
           "allowed": ["+Mail.Send"],
           "send_to": ["team@contoso.com", "reports@contoso.com"]
         }
       }
     }
   }
   ```

   The `+Mail.Send` overrides the default `forbidden` entry. The `send_to` list restricts which addresses this account can send to (optional but recommended).

3. **Re-authenticate** to pick up the new permission:

   ```bash
   outlook-cli auth logout --account work
   outlook-cli auth login --account work
   ```

4. **Verify** the token has the scope:

   ```bash
   outlook-cli auth status --account work
   # Check "Scopes:" includes Mail.Send
   ```

For **delegate sending** (`--as`), you need `Mail.Send.Shared` instead. See [DELEGATE-ACCESS.md](DELEGATE-ACCESS.md).

---

## Delta Token Expired During Watch Mode

### Symptom

- Watch mode logs: `"Delta token expired, performing full re-sync"`
- A burst of old events appears as if they're new
- Watch mode pauses longer than usual, then resumes

### Cause

Microsoft Graph delta tokens expire after approximately **30 days of inactivity**. If watch mode hasn't run for that long, the stored delta token in `~/.outlook-cli/delta-<alias>.json` is no longer valid. Graph API returns a `410 Gone` response, forcing a full re-sync.

During re-sync, the watcher fetches all current items to establish a new baseline. It should suppress duplicate events, but a brief burst of activity is normal.

### Fix

1. **Wait for re-sync to complete** — this is automatic. Watch mode detects the expired token, performs a full sync, and resumes normal delta polling. No action is required.

2. **Force a clean re-sync** if events seem stuck or duplicated:

   ```bash
   # Stop the watch process (Ctrl+C)

   # Delete delta tokens for the affected account
   rm ~/.outlook-cli/delta-work.json

   # Restart watch
   outlook-cli watch --account work
   ```

3. **Prevent expiry** by keeping watch mode running. Even a very long interval (e.g., `--interval 3600` for hourly checks) keeps the delta token fresh.

4. **In production**, run watch mode as a service that auto-restarts:

   ```powershell
   # Windows — use Task Scheduler or a service wrapper
   # Linux — use systemd or supervisord
   # Docker — use restart: always
   ```

---

## Getting More Help

For any issue not covered here:

1. **Run with `--verbose`** for detailed logging:
   ```bash
   outlook-cli mail inbox --verbose
   ```

2. **Check auth status** to verify tokens and scopes:
   ```bash
   outlook-cli auth status --account work
   ```

3. **Review related docs**:
   - [self-hosting.md](self-hosting.md) — Setup and configuration
   - [architecture.md](architecture.md) — How it all works
   - [SECURITY.md](SECURITY.md) — Security model
   - [MULTI-ACCOUNT.md](MULTI-ACCOUNT.md) — Multi-account details
   - [DELEGATE-ACCESS.md](DELEGATE-ACCESS.md) — Delegate access setup

4. **File an issue**: [github.com/jeffstall/outlook-cli/issues](https://github.com/jeffstall/outlook-cli/issues)

---

## COM Bridge Connection Issues

### Bridge not reachable (ECONNREFUSED)

**Symptoms:** CLI commands fail with `ECONNREFUSED` or `fetch failed` when using a bridge account.

**Cause:** The COM Bridge server is not running on the host machine, or the port/host is wrong.

**Fix:**
1. Verify the bridge is running on the host machine
2. Check `bridgeUrl` in your `accounts.json` matches the bridge's configured host and port
3. Test connectivity: `curl http://bridge-host:9080/health` (health endpoint requires no auth)
4. Ensure firewall allows the configured port

### HMAC Authentication Failures (401)

**Symptoms:** Every request returns `401 Unauthorized`.

**Cause:** The `bridgeSecret` in the CLI's `accounts.json` doesn't match the `bridgeSecret` in the bridge's `bridge.json`.

**Fix:**
1. Copy the exact same secret string to both config files
2. Ensure no trailing whitespace or newlines in the secret
3. Check clock synchronization — HMAC includes a timestamp and the bridge rejects requests older than 60 seconds

### Read-Only Mode Blocking Writes (403)

**Symptoms:** Write operations (send, draft, delete, move) return `403 Forbidden`.

**Cause:** The bridge is configured with `accessMode: "read-only"`.

**Fix:** Change `accessMode` to `"read-write"` in the bridge's `bridge.json` and restart the bridge.

### Outlook Not Connected (500 COM Error)

**Symptoms:** Bridge returns `500` errors with COM-related messages.

**Cause:** Outlook Desktop is not running, not signed in, or the bridge is running in a non-interactive session (no desktop).

**Fix:**
1. Start Outlook Desktop on the bridge machine
2. Ensure the correct email account is configured and signed in
3. The bridge must run in an **interactive user session** — COM automation cannot work in a headless Windows Service without special configuration
