# Setting Up outlook-cli with OpenClaw

This guide walks you through installing outlook-cli, connecting it to your Microsoft 365 account, and registering it as an OpenClaw skill so your agent can read, search, and send email.

---

## 1. Prerequisites

Before you begin, make sure you have:

- **Node.js 18+** (if installing via npm) — or download the native binary from the [GitHub Releases](https://github.com/jeffstall/outlook-cli/releases) page
- **An Azure AD app registration** (created in step 3 below)
- **OpenClaw installed and running** — see [OpenClaw docs](https://docs.openclaw.dev) for installation

Verify Node.js (if using npm):

```bash
node --version   # must be v18.0.0 or later
```

---

## 2. Install outlook-cli

### Option A: Native binary (recommended)

1. Download the latest release for your platform from [GitHub Releases](https://github.com/jeffstall/outlook-cli/releases).
2. Extract the archive and place the binary on your `PATH`:

   **Windows (PowerShell):**
   ```powershell
   Expand-Archive outlook-cli-win-x64.zip -DestinationPath "$env:LOCALAPPDATA\outlook-cli"
   $env:PATH += ";$env:LOCALAPPDATA\outlook-cli"
   # To make permanent, add to your profile or system PATH
   ```

   **Linux / macOS:**
   ```bash
   tar xzf outlook-cli-linux-x64.tar.gz -C /usr/local/bin
   chmod +x /usr/local/bin/outlook-cli
   ```

### Option B: npm install

```bash
npm install -g outlook-cli
```

### Verify

```bash
outlook-cli --version
```

You should see a version number like `1.x.x`.

---

## 3. Configure Azure AD App

You need an Azure AD (Entra ID) app registration so outlook-cli can authenticate with Microsoft Graph.

1. Go to the [Azure Portal → App registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade).
2. Click **New registration**.
3. Fill in:
   - **Name:** `outlook-cli`
   - **Supported account types:** "Accounts in this organizational directory only" (single tenant) or "Accounts in any organizational directory and personal Microsoft accounts" (multi-tenant + personal)
   - **Redirect URI:** Select **Public client/native (mobile & desktop)** and enter `http://localhost`
4. Click **Register**. Copy the **Application (client) ID** — you will need it below.

### Add API permissions

1. In your app registration, go to **API permissions → Add a permission → Microsoft Graph → Delegated permissions**.
2. Add the following permissions:

   | Permission | Purpose |
   |---|---|
   | `Mail.Read` | Read email messages |
   | `Mail.ReadWrite` | Move, archive, flag messages |
   | `Mail.Send` | Send email |
   | `Calendars.ReadWrite` | Read and create calendar events |
   | `Contacts.Read` | Read contacts |
   | `Files.Read` | Read OneDrive attachments (optional) |
   | `Files.ReadWrite` | Save attachments to OneDrive (optional) |

3. Click **Grant admin consent** if you are a tenant admin, or ask your admin to do so.

> **⚠️ Security note:** `Mail.ReadWrite.All` (application-level access to all mailboxes) is **never allowed** and will be rejected by outlook-cli's built-in token validator.

---

## 4. Authenticate

### Interactive login (desktop with a browser)

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID
```

A browser window opens. Sign in with your Microsoft 365 account and grant the requested permissions.

### Device-code login (headless servers, SSH sessions)

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code
```

The CLI prints a URL and a one-time code. Open the URL on any device, enter the code, and sign in.

### Verify authentication

```bash
outlook-cli auth status --json
```

You should see your account email and a valid token expiration timestamp.

---

## 5. Install the Skill

The `skill/openclaw/` directory contains the OpenClaw skill definition and helper scripts.

### Option A: Run the setup script

```powershell
# Windows
.\skill\openclaw\setup.ps1 -ClientId YOUR_CLIENT_ID
```

```bash
# Linux / macOS
./skill/openclaw/setup.sh --client-id YOUR_CLIENT_ID
```

The script copies the skill files to OpenClaw's managed skills path and configures the client ID.

### Option B: Manual copy

1. Copy the `skill/openclaw/` directory to your OpenClaw workspace or managed skills path:

   ```bash
   cp -r skill/openclaw/ ~/.openclaw/skills/outlook/
   ```

2. Edit `~/.openclaw/skills/outlook/config.yaml` and set your client ID:

   ```yaml
   client_id: YOUR_CLIENT_ID
   ```

### Verify

```bash
openclaw skills list
```

You should see `outlook` in the list of registered skills.

---

## 6. Start the Gateway Channel

The gateway connects OpenClaw to outlook-cli's watch mode, enabling real-time email monitoring.

### Option A: Webhook mode (recommended)

Webhook mode delivers events instantly with no polling delay. It requires [cloudflared](https://developers.cloudflare.com/cloudflare-one/connections/connect-networks/downloads/) for the tunnel.

1. Install cloudflared:

   ```bash
   # macOS
   brew install cloudflared

   # Windows (winget)
   winget install Cloudflare.cloudflared

   # Linux
   curl -fsSL https://pkg.cloudflare.com/cloudflare-main.gpg | sudo tee /usr/share/keyrings/cloudflare-main.gpg >/dev/null
   sudo apt install cloudflared
   ```

2. Start the gateway:

   ```powershell
   # Windows
   .\skill\openclaw\gateway.ps1
   ```

   ```bash
   # Linux / macOS
   ./skill/openclaw/gateway.sh
   ```

### Option B: Fast-poll mode

If you cannot install cloudflared, the gateway falls back to fast-poll mode automatically. This works without any tunnel but has 5–10 second latency.

```bash
./skill/openclaw/gateway.sh   # starts in fast-poll mode if cloudflared is not found
```

### Configure in OpenClaw

Add the channel to your OpenClaw configuration (e.g., `~/.openclaw/config.yaml`):

```yaml
channels:
  - name: outlook
    type: process
    command: outlook-cli watch --mode webhook --jsonl
    format: jsonl
```

---

## 7. Verify

Test the integration by asking your OpenClaw agent to interact with your mailbox:

1. **List recent emails:**

   ```
   Read my latest 5 emails
   ```

2. **Search for a message:**

   ```
   Search my inbox for messages from alice@example.com
   ```

3. **Check calendar:**

   ```
   What meetings do I have tomorrow?
   ```

If all three work, your setup is complete.

---

## 8. Multi-Account Setup (Optional)

You can configure multiple accounts — for example, a **read-only monitor** for inbox watching and a **read-write agent account** for sending and organizing mail.

### Add a read-only monitor account

```bash
outlook-cli account add monitor \
  --client-id YOUR_MONITOR_CLIENT_ID \
  --mode read-only
```

### Add a read-write agent account

```bash
outlook-cli account add agent \
  --client-id YOUR_AGENT_CLIENT_ID
```

### Authenticate both accounts

```bash
outlook-cli auth login --account monitor --device-code
outlook-cli auth login --account agent --device-code
```

### Use a specific account in commands

```bash
outlook-cli mail list --account monitor
outlook-cli mail send --account agent --to bob@example.com --subject "Hello"
```

---

## 9. Troubleshooting

| Problem | Solution |
|---|---|
| **"Token expired" or "401 Unauthorized"** | Re-run `outlook-cli auth login --client-id YOUR_CLIENT_ID` to refresh your token. |
| **"outlook-cli not found"** | Make sure the binary is on your `PATH`. You can also set the `OUTLOOK_CLI_BIN` environment variable to the full path. |
| **"cloudflared not found"** | The gateway falls back to fast-poll mode. Install cloudflared for instant webhook delivery. |
| **"Permission denied" on Graph API calls** | Check that your Azure AD app has the required API permissions and admin consent was granted. |
| **Slow email delivery (5–10s delay)** | You are in fast-poll mode. Install cloudflared and restart the gateway for webhook mode. |

### Run a health check

```bash
outlook-cli doctor
```

This checks your authentication status, token validity, API connectivity, and configuration.

### Enable verbose logging

```bash
outlook-cli mail list --verbose
```

Or set the environment variable:

```bash
export OUTLOOK_CLI_LOG_LEVEL=debug   # Linux/macOS
$env:OUTLOOK_CLI_LOG_LEVEL = "debug" # Windows PowerShell
```
