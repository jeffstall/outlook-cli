# COM Bridge Deployment Guide

> For enterprise IT administrators deploying outlook-bridge in production environments.

---

## Table of Contents

1. [Architecture Overview](#1-architecture-overview)
2. [Prerequisites](#2-prerequisites)
3. [Installation](#3-installation)
4. [Configuration](#4-configuration)
5. [Bridge Secret Management](#5-bridge-secret-management)
6. [Running as a Service](#6-running-as-a-service)
7. [Health Monitoring](#7-health-monitoring)
8. [Network Security](#8-network-security)
9. [Logging and Privacy](#9-logging-and-privacy)
10. [Operational Runbook](#10-operational-runbook)
11. [Version Compatibility](#11-version-compatibility)

---

## 1. Architecture Overview

The COM Bridge is an HTTP server that runs on a Windows machine with Outlook Desktop
installed. It lets the outlook-cli (running on any machine) access Outlook mail,
calendar, and contacts through Outlook's COM automation interface instead of the
Microsoft Graph API.

### Trust Boundaries

```
┌─────────────────────┐         ┌──────────────────────────────────────────┐
│   CLI (untrusted)   │  HMAC   │       Windows Host (trusted)            │
│                     │ ──────► │                                          │
│  Any machine        │  HTTP   │  outlook-bridge.exe ──► Outlook COM     │
│  Any OS             │ localhost│  (user session)         ──► Exchange    │
└─────────────────────┘         └──────────────────────────────────────────┘
```

Key points:

- **CLI is untrusted.** All security enforcement happens on the bridge side.
- **Bridge runs in a user session** — COM automation requires an interactive desktop.
- **HMAC-SHA256** authenticates every request (timestamp + nonce prevent replay).
- **Bridge only exposes what Outlook COM provides** — no direct Exchange or Graph access.
- **Localhost by default** — the bridge listens on `127.0.0.1`, not a network interface.

---

## 2. Prerequisites

| Requirement | Details |
|-------------|---------|
| **Operating System** | Windows 10+ or Windows Server 2019+ |
| **Outlook** | Outlook Desktop (classic) — **NOT** "new Outlook", **NOT** Outlook Web |
| **.NET Runtime** | 8.0+ (or use the self-contained NativeAOT binary which bundles it) |
| **User Session** | Interactive session required — **NOT** Session 0 (COM requires a desktop) |
| **Port** | 8465 (default) available on localhost |
| **PowerShell** | 7.0+ for management scripts |

> **Important:** Outlook must be running and connected to Exchange before the bridge
> starts. The bridge automates Outlook — it does not replace it.

---

## 3. Installation

### Step 1: Copy the Published Binary

Copy the contents of the `publish-bridge/` directory to your deployment directory
(e.g., `C:\Tools\outlook-bridge\`).

### Step 2: Verify the Binary

```powershell
.\outlook-bridge.exe --help
```

Expected output: a summary of bridge configuration options and usage.

```powershell
.\outlook-bridge.exe --version
```

Expected output: the bridge version number.

### Step 3: Copy Management Scripts

Copy these scripts to the same directory as the bridge binary (or keep them in a
known location):

- `bridge-config.ps1` — generates secrets, registers CLI accounts
- `bridge-start.ps1` — starts the bridge with health-check verification
- `bridge-stop.ps1` — stops the running bridge process

---

## 4. Configuration

All configuration lives in `~/.outlook-cli/bridge.json` (where `~` is the user's
home directory, e.g., `C:\Users\svcOutlook\.outlook-cli\bridge.json`).

### bridge.json Reference

```json
{
    "bridgeSecret": "e180e343d36e32e10cbef1d562f1d16a...",
    "port": 8465,
    "bind": "localhost",
    "mode": "full",
    "redactPii": false,
    "sendControls": {
        "allowedRecipients": ["*@contoso.com", "*@fabrikam.com"],
        "blockedRecipients": ["*@competitor.com"],
        "maxRecipients": 25,
        "requireSubject": true
    },
    "accounts": {
        "work":   { "storeId": "0000000038A..." },
        "shared": { "storeId": "0000000047B..." }
    }
}
```

### Configuration Fields

| Field | Default | Description |
|-------|---------|-------------|
| `bridgeSecret` | *(none)* | HMAC shared secret. Must match the CLI's account config. **Required for production.** |
| `port` | `8465` | HTTP listen port. |
| `bind` | `"localhost"` | Listen address. **Never set to `0.0.0.0`** — see [Network Security](#8-network-security). |
| `mode` | `"full"` | `"full"` or `"read-only"`. Read-only blocks all write operations. |
| `redactPii` | `false` | When `true`, redacts email addresses and personal data in responses before they leave the bridge. |
| `sendControls` | *(none)* | Fine-grained restrictions on outbound email. Only applies when mode is `"full"`. |
| `accounts` | *(none)* | Maps aliases to Outlook store IDs for multi-account setups. |

### Security Configuration

#### Read-Only Mode

Set `"mode": "read-only"` to block **all** write operations — send, delete, move,
flag, and any other modifications. The bridge enforces this regardless of what the
CLI requests.

Use this when the CLI user only needs to read mail and calendar data.

#### Send Controls

Even in `"full"` mode, restrict outbound email with `sendControls`:

| Setting | Type | Description |
|---------|------|-------------|
| `allowedRecipients` | Glob list | Only these recipient patterns are permitted. Empty = allow all. |
| `blockedRecipients` | Glob list | These recipient patterns are always rejected (checked after allowed). |
| `maxRecipients` | Integer | Maximum recipients per email. `0` = unlimited. |
| `requireSubject` | Boolean | Reject emails with empty subjects. |

Example — internal-only sending:

```json
"sendControls": {
    "allowedRecipients": ["*@contoso.com"],
    "blockedRecipients": [],
    "maxRecipients": 50,
    "requireSubject": true
}
```

#### Bridge Secret Requirements

- Must be at least 32 characters (64 hex characters recommended).
- Must be cryptographically random — do not use passwords or guessable strings.
- Generate with `bridge-config.ps1` (see next section).

---

## 5. Bridge Secret Management

The bridge secret is a 256-bit (32-byte) cryptographically random value used for
HMAC-SHA256 request authentication. Both the bridge and CLI must share the same secret.

### Generation

```powershell
.\bridge-config.ps1
```

This generates a new secret (if one doesn't exist), writes it to
`~/.outlook-cli/bridge.json`, and registers a CLI account pointing to the bridge.

To force a new secret even if one exists:

```powershell
.\bridge-config.ps1 -RotateSecret
```

### Distribution

The secret must be present in two places:

1. **Bridge side:** `~/.outlook-cli/bridge.json` → `bridgeSecret` field
2. **CLI side:** registered via `bridge-config.ps1` (stored in the CLI's account config)

Guidelines:

- **Never transmit the secret over unencrypted channels** (no plain email, no chat).
- **Use a secrets manager** when available (Azure Key Vault, HashiCorp Vault, etc.).
- **Limit file permissions** on `bridge.json` to the bridge service account only.

### Rotation Procedure

1. Generate a new secret:
   ```powershell
   .\bridge-config.ps1 -RotateSecret
   ```
2. Restart the bridge:
   ```powershell
   .\bridge-stop.ps1
   Start-Sleep -Seconds 2
   .\bridge-start.ps1
   ```
3. Update all CLI clients — re-run `bridge-config.ps1` on each client machine
   (or manually update the account's bridge secret).
4. Verify with a health check:
   ```powershell
   Invoke-RestMethod http://localhost:8465/health
   ```
5. Confirm authenticated requests succeed from each CLI client.

> **Note:** During rotation, there is a brief window where existing CLI clients
> will receive 401 errors until they are updated with the new secret.

---

## 6. Running as a Service

### Task Scheduler (Recommended)

Because COM automation requires an interactive desktop, the bridge **cannot** run as
a Windows Service (Session 0 has no desktop). Use Task Scheduler instead.

Create a scheduled task with these settings:

| Setting | Value |
|---------|-------|
| **Trigger** | At log on (for the service account user) |
| **Action** | Start a program: `powershell.exe -File C:\Tools\outlook-bridge\bridge-start.ps1` |
| **Run only when user is logged on** | ✅ Yes (required for COM) |
| **Working directory** | `C:\Tools\outlook-bridge\` (your deployment directory) |
| **Restart on failure** | ✅ Restart every 1 minute, up to 3 times |

Example PowerShell to create the task:

```powershell
$action  = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-NoProfile -File C:\Tools\outlook-bridge\bridge-start.ps1" `
    -WorkingDirectory "C:\Tools\outlook-bridge"

$trigger = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"

$settings = New-ScheduledTaskSettingsSet `
    -RestartCount 3 `
    -RestartInterval (New-TimeSpan -Minutes 1) `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries

Register-ScheduledTask `
    -TaskName "Outlook COM Bridge" `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Description "Starts the outlook-bridge COM proxy server at logon."
```

### Important: NOT Session 0

| ❌ Don't | ✅ Do |
|----------|-------|
| Run as a Windows Service (`sc.exe create ...`) | Run via Task Scheduler at logon |
| Run in Session 0 | Run in an interactive user session |
| Use `SYSTEM` or `NETWORK SERVICE` accounts | Use a named service account that logs in |

Windows services run in Session 0, which has no desktop. COM automation (Outlook)
requires a desktop session. If you attempt to run the bridge as a Windows Service,
Outlook COM calls will fail silently or throw `0x800401F0` (CO_E_NOTINITIALIZED).

---

## 7. Health Monitoring

### /health Endpoint

The bridge exposes an unauthenticated health endpoint:

```
GET http://localhost:8465/health
```

Response:

```json
{
    "status": "ok",
    "outlook": "connected",
    "mode": "full",
    "email": "user@contoso.com",
    "uptime": 3600
}
```

### Monitoring Recommendations

| Check | Method | Frequency | Alert Condition |
|-------|--------|-----------|-----------------|
| Bridge alive | `GET /health` | Every 60 seconds | No response or timeout |
| Outlook connected | Parse `outlook` field | Every 60 seconds | `outlook` ≠ `"connected"` |
| Process running | `Get-Process -Name outlook-bridge` | Every 60 seconds | Process not found |
| Port listening | `Test-NetConnection -Port 8465` | Every 5 minutes | Port not listening |

Example monitoring script:

```powershell
try {
    $health = Invoke-RestMethod http://localhost:8465/health -TimeoutSec 5
    if ($health.status -ne "ok" -or $health.outlook -ne "connected") {
        Write-Warning "Bridge unhealthy: status=$($health.status), outlook=$($health.outlook)"
        # Send alert...
    }
} catch {
    Write-Error "Bridge unreachable: $_"
    # Send alert...
}
```

---

## 8. Network Security

### Localhost Only (Default)

The bridge binds to `localhost` (`127.0.0.1`) by default. This means:

- Only processes on the same machine can connect.
- No inbound firewall rules are needed.
- No network exposure.

**This is the recommended configuration for most deployments.**

### If Remote Access Is Required

> ⚠️ **Remote access is not recommended.** If the CLI must run on a different machine,
> prefer an SSH tunnel or VPN rather than exposing the bridge directly.

If you must allow remote connections:

1. **SSH tunnel (preferred):**
   ```powershell
   # On the CLI machine, forward local port 8465 to the bridge host:
   ssh -L 8465:localhost:8465 user@bridge-host
   ```
   The bridge stays on localhost. No firewall changes needed.

2. **Direct network binding (use with extreme caution):**
   - Change `bind` in `bridge.json` to the specific interface IP (never `0.0.0.0`).
   - Create a Windows Firewall rule allowing inbound TCP on the bridge port from
     specific source IPs only.
   - HMAC authentication still protects every request, but network exposure increases
     the attack surface.

### Firewall Rules

| Deployment | Inbound Rule Needed? |
|------------|---------------------|
| Localhost only (default) | No |
| SSH tunnel | No (tunnel handles it) |
| Direct network binding | Yes — allow TCP on bridge port from specific IPs only |

---

## 9. Logging and Privacy

### What IS Logged

- Request method and path (e.g., `GET /api/mail/inbox`)
- Response status codes
- HMAC authentication result (pass/fail — **no secret material logged**)
- Error messages (user-friendly, no internal stack traces)
- Bridge startup and shutdown events
- Outlook connection state changes

### What is NEVER Logged

- Email content, subjects, or body text
- Credentials, tokens, or secrets
- HMAC signatures, nonces, or timestamps from auth headers
- Personal data (when `redactPii` is enabled)
- Full stack traces (error messages are user-facing only)

### PII Redaction

Enable `"redactPii": true` in `bridge.json` to redact email addresses and personal
identifiers in API responses **before** they leave the bridge. This is enforced on
the bridge side — the CLI never sees the unredacted data.

---

## 10. Operational Runbook

### Startup

```powershell
.\bridge-start.ps1
```

The script:
1. Checks for an already-running bridge process.
2. Checks that the configured port is available.
3. Starts `outlook-bridge.exe`.
4. Waits for the `/health` endpoint to respond (up to 15 seconds).
5. Displays connection status.

### Health Check

```powershell
Invoke-RestMethod http://localhost:8465/health
```

### Restart

```powershell
.\bridge-stop.ps1
Start-Sleep -Seconds 2
.\bridge-start.ps1
```

### Stop

```powershell
.\bridge-stop.ps1
```

The script finds and stops all `outlook-bridge` processes owned by the current user.

### Troubleshooting

| Symptom | Likely Cause | Fix |
|---------|-------------|-----|
| `ECONNREFUSED` on CLI | Bridge not running | Start bridge with `.\bridge-start.ps1`, check Task Scheduler |
| 401 on all requests | Secret mismatch | Verify `bridgeSecret` in `bridge.json` matches the CLI account config |
| "Port already in use" on startup | Another process on port 8465 | Run `.\bridge-stop.ps1` or check `Get-NetTCPConnection -LocalPort 8465` for the owning process |
| "Cannot connect to Outlook" | Outlook not running or not classic | Start Outlook Desktop (classic), verify it is signed in |
| Empty inbox results | Wrong Outlook store selected | Configure `storeId` in the `accounts` map — use `.\bridge-config.ps1 -ListAccounts` to see available stores |
| `0x800401F0` COM error | Bridge running in Session 0 | Move from Windows Service to Task Scheduler (see [Running as a Service](#6-running-as-a-service)) |
| Bridge exits immediately | Missing .NET runtime | Install .NET 8.0 Runtime or use the self-contained binary |
| Health check times out | Outlook slow to initialize COM | Increase `-HealthTimeout` on `bridge-start.ps1`, or use `-NoHealthCheck` and verify manually |

### Rollback

If a new bridge version has issues:

1. Stop the running bridge:
   ```powershell
   .\bridge-stop.ps1
   ```
2. Replace the binary with the previous version:
   ```powershell
   Copy-Item C:\Backups\outlook-bridge\* C:\Tools\outlook-bridge\ -Force
   ```
3. Start the bridge:
   ```powershell
   .\bridge-start.ps1
   ```
4. Verify with health check:
   ```powershell
   Invoke-RestMethod http://localhost:8465/health
   ```

---

## 11. Version Compatibility

| Component | Required | Recommended |
|-----------|----------|-------------|
| Windows | 10+ / Server 2019+ | 11 / Server 2022 |
| Outlook | Desktop 2019+ (classic) | Microsoft 365 (classic) |
| .NET Runtime | 8.0+ (if not using self-contained binary) | Use self-contained binary |
| PowerShell | 7.0+ | 7.4+ |

> **"New Outlook" and Outlook Web are not supported.** The bridge uses COM
> automation, which is only available in Outlook Desktop (classic). Microsoft 365's
> classic Outlook is the recommended version.
