# Operations Guide

A guide for team admins managing an outlook-cli deployment — covering binary distribution, monitoring, auditing, permissions, and upgrades.

---

## Table of Contents

1. [Binary Distribution](#1-binary-distribution)
2. [Monitoring](#2-monitoring)
3. [Auditing](#3-auditing)
4. [Permissions Management](#4-permissions-management)
5. [Upgrading](#5-upgrading)
6. [Common Admin Tasks](#6-common-admin-tasks)

---

## 1. Binary Distribution

### NativeAOT Publish

The .NET NativeAOT binary is a single ~10 MB executable with no runtime dependencies. This is the recommended distribution method for teams.

#### Build for all platforms

```powershell
# Build all platforms at once
./build.ps1 dotnet -Publish -Runtime all

# Or build for a specific platform
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r linux-x64 --self-contained /p:PublishAot=true -o publish/linux-x64
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r osx-arm64 --self-contained /p:PublishAot=true -o publish/osx-arm64
```

#### File share layout

Set up a central file share for your team:

```
\\server\tools\outlook-cli\
├── publish\
│   ├── win-x64\
│   │   └── outlook-cli.exe        # Windows x64 binary
│   ├── win-arm64\
│   │   └── outlook-cli.exe        # Windows ARM64 binary
│   ├── linux-x64\
│   │   └── outlook-cli              # Linux x64 binary
│   └── osx-arm64\
│       └── outlook-cli              # macOS Apple Silicon binary
├── config\
│   └── accounts.json.template      # Pre-configured accounts template
├── scripts\
│   ├── self-host-azure.ps1         # Admin: one-time Azure app setup
│   └── self-host-client.ps1        # User: per-machine setup
└── README.txt                      # Client ID + quick-start instructions
```

#### User onboarding

Each user runs the client setup script:

```powershell
# Point at your file share and client ID
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID -RepoPath \\server\tools\outlook-cli

# For work/school accounts with a specific tenant
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID -AccountAlias "work" -Tenant "contoso.onmicrosoft.com"
```

Or manually:

```bash
# Copy the binary to user's PATH
copy \\server\tools\outlook-cli\publish\win-x64\outlook-cli.exe C:\Users\jsmith\bin\

# Add account and authenticate
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com
outlook-cli auth login --account work
```

#### Node.js alternative

For teams that prefer Node.js (or need to modify the source):

```bash
git clone https://github.com/jeffstall/outlook-cli.git
cd outlook-cli && npm install
node bin/outlook-cli.js --version
```

---

## 2. Monitoring

### Operations log

outlook-cli logs all operations to a SQLite database at `~/.outlook-cli/operations.db`. This provides a complete audit trail of every command executed.

#### Querying the operations log

```bash
# View recent operations (using sqlite3 CLI)
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, command, account, status FROM operations ORDER BY timestamp DESC LIMIT 20;"

# View operations for a specific account
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, command, status FROM operations WHERE account = 'work' ORDER BY timestamp DESC LIMIT 10;"

# View failed operations
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, command, account, error FROM operations WHERE status = 'error' ORDER BY timestamp DESC;"

# Count operations by command type (last 24 hours)
sqlite3 ~/.outlook-cli/operations.db "SELECT command, COUNT(*) as count FROM operations WHERE timestamp > datetime('now', '-1 day') GROUP BY command ORDER BY count DESC;"
```

#### Operations log schema

| Column | Type | Description |
|---|---|---|
| `id` | INTEGER | Auto-incrementing primary key |
| `timestamp` | TEXT | ISO 8601 timestamp |
| `command` | TEXT | Command name (e.g., `mail inbox`, `auth login`) |
| `account` | TEXT | Account alias used |
| `delegate` | TEXT | Delegate user (if `--as` was used), null otherwise |
| `status` | TEXT | `success` or `error` |
| `error` | TEXT | Error message (if status is `error`) |
| `duration_ms` | INTEGER | Command execution time in milliseconds |

#### Watch mode monitoring

Watch mode logs each poll cycle. To check if watch is running and healthy:

```bash
# Check recent watch activity
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, command, status FROM operations WHERE command LIKE 'watch%' ORDER BY timestamp DESC LIMIT 5;"

# Check for watch errors in the last hour
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, error FROM operations WHERE command LIKE 'watch%' AND status = 'error' AND timestamp > datetime('now', '-1 hour');"
```

### Health checks

Quick checks an admin can run:

```bash
# Verify authentication is valid for all accounts
outlook-cli auth status --account work
outlook-cli auth status --account personal

# Verify Graph API connectivity
outlook-cli mail inbox --top 1 --account work

# Check binary version
outlook-cli --version
```

---

## 3. Auditing

### Who sent what, when

All email operations (drafts, sends, replies, forwards) are logged in the operations database:

```bash
# All send operations
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, account, delegate, status FROM operations WHERE command = 'mail send' ORDER BY timestamp DESC;"

# All draft creations
sqlite3 ~/.outlook-cli/operations.db "SELECT timestamp, account, delegate, status FROM operations WHERE command = 'mail draft' ORDER BY timestamp DESC;"

# All write operations in the last 7 days
sqlite3 ~/.outlook-cli/operations.db "
  SELECT timestamp, command, account, delegate, status
  FROM operations
  WHERE command IN ('mail draft', 'mail send', 'mail reply', 'mail forward', 'mail move', 'mail flag', 'calendar create')
    AND timestamp > datetime('now', '-7 days')
  ORDER BY timestamp DESC;
"
```

### Centralized auditing

For a team deployment, collect operations databases from each user's machine:

```powershell
# PowerShell — collect operations logs from multiple machines
$machines = @("ws01", "ws02", "ws03")
foreach ($m in $machines) {
    $src = "\\$m\C$\Users\*\.outlook-cli\operations.db"
    $dest = "\\server\audit\operations-$m.db"
    Copy-Item $src $dest -ErrorAction SilentlyContinue
}
```

Or point users at a shared operations database (set via environment variable if supported), or aggregate logs via a scheduled task that copies the SQLite file.

### Microsoft 365 admin audit logs

For organization-level auditing, Microsoft 365 admin center also logs Graph API activity:

- **Entra admin center** → Sign-in logs → Filter by application name "outlook-cli"
- **Microsoft Purview** → Audit → Search for Graph API activity

These logs are independent of outlook-cli and capture all API calls made with your app registration.

---

## 4. Permissions Management

### Per-account permissions config

Permissions are defined in `~/.outlook-cli/accounts.json`. For team deployments, distribute a standardized config.

#### Restrictive baseline (recommended)

```json
{
  "defaults": {
    "permissions": {
      "allowed": ["User.Read", "Mail.Read", "Mail.ReadWrite", "Calendars.Read", "Calendars.ReadWrite", "offline_access"],
      "forbidden": ["Mail.Send"]
    }
  },
  "accounts": {
    "work": {
      "clientId": "YOUR_SHARED_CLIENT_ID",
      "tenant": "contoso.onmicrosoft.com"
    }
  },
  "default": "work"
}
```

This config:
- Allows reading and drafting email, reading and creating calendar events
- **Blocks sending** email entirely (Mail.Send is forbidden by default)
- Works for most read/draft workflows

#### Enabling send for specific accounts

```json
{
  "defaults": {
    "permissions": {
      "forbidden": ["Mail.Send"]
    }
  },
  "accounts": {
    "read-only": {
      "clientId": "...",
      "tenant": "contoso.onmicrosoft.com"
    },
    "power-user": {
      "clientId": "...",
      "tenant": "contoso.onmicrosoft.com",
      "permissions": {
        "allowed": ["+Mail.Send"],
        "send_to": ["team@contoso.com", "reports@contoso.com"]
      }
    }
  }
}
```

The `power-user` account can send, but only to whitelisted addresses. The `read-only` account inherits the default and cannot send at all.

#### Permission inheritance

Accounts can inherit from a parent account:

```json
{
  "accounts": {
    "base": {
      "clientId": "...",
      "permissions": { "allowed": ["Mail.Read", "Calendars.Read"] }
    },
    "extended": {
      "clientId": "...",
      "parent": "base",
      "permissions": { "allowed": ["+Mail.ReadWrite", "+Calendars.ReadWrite"] }
    }
  }
}
```

`extended` inherits from `base` and adds write permissions on top.

#### Permission modifiers reference

| Modifier | Meaning | Example |
|---|---|---|
| (none) | Replace the entire list | `"allowed": ["Mail.Read"]` |
| `+` | Add to inherited list | `"+Mail.Send"` |
| `-` | Remove from inherited list | `"-Calendars.ReadWrite"` |

### Azure App Registration permissions

The `accounts.json` permissions control what the CLI will *request*. The Azure App Registration controls what Microsoft will *grant*. Both must align:

1. **Azure app** must have the permission registered (delegated, not application)
2. **accounts.json** must include it in `allowed` and not in `forbidden`
3. **User** must have consented to the permission (happens during login)

For work/school accounts, an admin may need to grant tenant-wide consent:

**Entra admin center → Enterprise applications → outlook-cli → Permissions → Grant admin consent for [org]**

---

## 5. Upgrading

### Version detection

Check the currently deployed version:

```bash
# Check Node.js version
node bin/outlook-cli.js --version

# Check .NET binary version
outlook-cli.exe --version
```

Compare against the latest in the repository:

```bash
git fetch origin
git log --oneline HEAD..origin/main | head -5
```

### Upgrade process

#### Node.js

```bash
cd /path/to/outlook-cli
git pull
npm install
node bin/outlook-cli.js --version    # Verify
```

#### .NET NativeAOT binary

```bash
cd /path/to/outlook-cli
git pull

# Rebuild the binary
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64

# Or rebuild all platforms
./build.ps1 dotnet -Publish -Runtime all

# Copy to file share
copy publish\win-x64\outlook-cli.exe \\server\tools\outlook-cli\publish\win-x64\
```

#### Config migration

After upgrading, check if config files need changes:

1. **Run a smoke test** — if commands work, the config is compatible:
   ```bash
   outlook-cli auth status --account work
   outlook-cli mail inbox --top 1 --account work
   ```

2. **Check for deprecation warnings** — run with `--verbose` to see any config migration messages:
   ```bash
   outlook-cli mail inbox --verbose
   ```

3. **Review release notes** for any breaking config changes. If `accounts.json` schema changed, the tool will typically show a clear error message indicating which fields need to be updated.

### Rolling upgrades for teams

1. **Test on one machine first** — upgrade your own workstation, run smoke tests
2. **Update the file share** — copy new binary to `\\server\tools\outlook-cli\publish\`
3. **Notify the team** — users running the binary from the file share get the new version automatically on next invocation
4. **Users with local copies** must manually update their binary

---

## 6. Common Admin Tasks

### Onboarding a new team member

```bash
# 1. Give them the Client ID and tenant (these are not secrets)
# 2. They run:
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com
outlook-cli auth login --account work

# 3. Verify:
outlook-cli auth status --account work
outlook-cli mail inbox --top 1 --account work
```

Or use the setup script:

```powershell
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID -AccountAlias "work" -Tenant "contoso.onmicrosoft.com"
```

### Offboarding a team member

On the user's machine (or remotely):

```bash
# Remove the account and cached tokens
outlook-cli auth logout --account work
outlook-cli account remove work

# Or delete the entire config directory
rm -rf ~/.outlook-cli/
```

On the Azure side:
- **Entra admin center → Enterprise applications → outlook-cli → Users and groups** — remove the user
- The user's refresh token will stop working within ~1 hour (access token expiry)

### Revoking a single user's access

If you need to immediately revoke access without touching their machine:

1. **Entra admin center → Users → [user] → Revoke sessions** — invalidates all tokens immediately
2. The user's cached refresh token will fail on next use

### Rotating the Azure App credentials

If you suspect the app registration is compromised:

1. **Entra admin center → App registrations → outlook-cli → Certificates & secrets**
2. This is a public client (no secret to rotate). The security boundary is the user's own refresh token.
3. To force all users to re-authenticate, you can delete and re-create the app registration with a new Client ID. All users will need to update their `accounts.json`.

### Setting up watch mode as a service

#### Windows (Task Scheduler)

```powershell
# Create a scheduled task that runs watch mode at startup
$action = New-ScheduledTaskAction -Execute "C:\tools\outlook-cli.exe" -Argument "watch --account work --interval 60"
$trigger = New-ScheduledTaskTrigger -AtStartup
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
Register-ScheduledTask -TaskName "outlook-cli-watch" -Action $action -Trigger $trigger -Settings $settings -User "DOMAIN\jsmith"
```

#### Linux (systemd)

```ini
# /etc/systemd/system/outlook-cli-watch.service
[Unit]
Description=outlook-cli watch mode
After=network-online.target

[Service]
Type=simple
User=jsmith
ExecStart=/usr/local/bin/outlook-cli watch --account work --interval 60
Restart=always
RestartSec=30
Environment=OUTLOOK_CLI_PASSPHRASE=your-passphrase

[Install]
WantedBy=multi-user.target
```

```bash
sudo systemctl enable outlook-cli-watch
sudo systemctl start outlook-cli-watch
sudo systemctl status outlook-cli-watch
```

### Backing up configuration

```bash
# Back up the entire config directory
cp -r ~/.outlook-cli/ ~/outlook-cli-backup-$(date +%Y%m%d)/

# Key files to preserve:
# - accounts.json      (account definitions and permissions)
# - aliases.json       (contact aliases)
# - token-cache-*.bin  (encrypted tokens — machine-specific unless OUTLOOK_CLI_PASSPHRASE is set)
# - delta-*.json       (watch mode state — can be regenerated)
# - operations.db      (audit log — preserve for compliance)
```

### Checking deployment health across machines

```powershell
# PowerShell — check version and auth status on multiple machines
$machines = @("ws01", "ws02", "ws03")
foreach ($m in $machines) {
    Write-Host "=== $m ===" -ForegroundColor Cyan
    Invoke-Command -ComputerName $m -ScriptBlock {
        & "C:\tools\outlook-cli.exe" --version
        & "C:\tools\outlook-cli.exe" auth status --account work
    }
}
```

---

## Related Documentation

- [self-hosting.md](self-hosting.md) — Initial setup guide
- [troubleshooting.md](troubleshooting.md) — Common issues and fixes
- [architecture.md](architecture.md) — System architecture
- [SECURITY.md](SECURITY.md) — Security model and threat analysis
- [MULTI-ACCOUNT.md](MULTI-ACCOUNT.md) — Multi-account details
- [WATCH-MODE.md](WATCH-MODE.md) — Watch mode and rules engine
