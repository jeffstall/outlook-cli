# Self-Hosting Guide

A step-by-step guide to setting up outlook-cli for yourself or your team. No prior Azure experience required.

---

## Table of Contents

1. [Prerequisites](#1-prerequisites)
2. [Register an Azure App (5 minutes)](#2-register-an-azure-app)
3. [Install outlook-cli](#3-install-outlook-cli)
4. [Authenticate Your First Account](#4-authenticate-your-first-account)
5. [Verify It Works](#5-verify-it-works)
6. [Common Operations](#6-common-operations)
7. [Add More Accounts](#7-add-more-accounts)
8. [Configure Permissions](#8-configure-permissions)
9. [Set Up Watch Mode](#9-set-up-watch-mode)
10. [OpenClaw / NanoClaw Integration](#10-openclaw--nanoclaw-integration)
11. [Rolling Out to Your Team](#11-rolling-out-to-your-team)
12. [Troubleshooting](#12-troubleshooting)

---

## 1. Prerequisites

You need:

- **A Microsoft account** — personal (Outlook.com), work (Microsoft 365), or school. If you have an email address ending in `@outlook.com`, `@hotmail.com`, `@live.com`, or your company uses Microsoft 365, you're set.
- **Node.js 18+** (for the Node.js version) or **.NET 8 SDK** (for the .NET version). You only need one.
- A computer running **Windows**, **macOS**, or **Linux**.

**Cost:** Everything here is free. The Azure App Registration is free. The Microsoft Graph API calls are free (included with any Microsoft account). outlook-cli is MIT licensed.

---

## 2. Register an Azure App

This is a one-time setup. Once registered, the same app can be shared by everyone in your organization.

### What is an Azure App Registration?

When outlook-cli connects to your email, Microsoft needs to know *which program* is asking for access. An "App Registration" is like a name tag — it says "I'm outlook-cli, and I'd like to read this user's email." It's free and takes about 5 minutes.

### Option A: Use the Azure Portal (visual, point-and-click)

#### Step 2.1: Open the App Registrations page

Go to one of these URLs (they both go to the same place):

- **Recommended:** [https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade)
- **Alternative:** [https://portal.azure.com](https://portal.azure.com) → type **"App registrations"** in the search bar at the top → click the result

Sign in with your Microsoft account. If you see a "Welcome" screen or "Get started" page, look for **"App registrations"** in the left sidebar or search bar.

> **Can't find it?** The Azure portal has a confusing number of menus. The direct link above is the fastest way. If even that doesn't work, try: portal.azure.com → hamburger menu (☰) → "Microsoft Entra ID" → "App registrations" in the left sidebar.

#### Step 2.2: Create a new registration

1. Click the **"+ New registration"** button at the top
2. Fill in the form:

   | Field | What to enter |
   |---|---|
   | **Name** | `outlook-cli` (or any name you want) |
   | **Supported account types** | Select **"Accounts in any organizational directory and personal Microsoft accounts"** — this is the most flexible option and works for both personal and work accounts |
   | **Redirect URI** | Leave this blank for now (we'll add it next) |

3. Click **"Register"**

#### Step 2.3: Copy your Client ID

After registering, you'll land on the app's **Overview** page. You'll see two important values:

- **Application (client) ID** — a long string like `a1b2c3d4-e5f6-7890-abcd-ef1234567890`. **Copy this.** You'll need it in every step below.
- **Directory (tenant) ID** — you can ignore this for now (outlook-cli defaults to `common`, which works for most people).

> 💡 **Tip:** Save the Client ID somewhere handy — a sticky note, a password manager, a text file. You'll use it once per computer you set up.

#### Step 2.4: Add the redirect URI

1. In the left sidebar, click **"Authentication"**
2. Click **"+ Add a platform"**
3. Select **"Mobile and desktop applications"**
4. Under **Custom redirect URIs**, type: `http://localhost:53847/callback`
5. Click **"Configure"**
6. Scroll down to **"Advanced settings"**
7. Find **"Allow public client flows"** and set it to **Yes**
8. Click **"Save"** at the top of the page

#### Step 2.5: Add API permissions

This tells Microsoft which data outlook-cli is allowed to access.

1. In the left sidebar, click **"API permissions"**
2. Click **"+ Add a permission"**
3. Select **"Microsoft Graph"** (it's usually the first option)
4. Select **"Delegated permissions"** (NOT "Application permissions")
5. In the search box, search for and check each of these:

**Required permissions (add all of these):**

| Permission | What it does |
|---|---|
| `User.Read` | Read your profile (usually already added) |
| `Mail.Read` | Read your email |
| `Mail.ReadWrite` | Create drafts, move messages, flag messages |
| `Calendars.Read` | Read your calendar |
| `Calendars.ReadWrite` | Create calendar events |
| `offline_access` | Stay logged in (refresh tokens) |

**Optional — for delegate access (shared mailboxes):**

| Permission | What it does |
|---|---|
| `Mail.Read.Shared` | Read another user's mailbox (if they've granted you access) |
| `Mail.ReadWrite.Shared` | Create drafts in another user's mailbox |
| `Mail.Send.Shared` | Send on behalf of another user |
| `Calendars.Read.Shared` | Read another user's calendar |

**Optional — for sending email:**

| Permission | What it does |
|---|---|
| `Mail.Send` | Send email from your own account |

6. Click **"Add permissions"**

> ⚠️ **Security note:** `Mail.Send` lets the CLI send email. If you don't need to send email from the CLI, leave it off. You can always add it later. The permission system in outlook-cli lets you control which accounts can send, even if the Azure app allows it.

> 🚫 **Never add these:** `Mail.ReadWrite.All`, `Calendars.ReadWrite.All`, or any permission ending in `.All` — those give application-level access to every user's mailbox, which is dangerous and unnecessary.

### Option B: Use the PowerShell script (automated)

Run the provided script from the `scripts/` directory:

```powershell
# Basic setup (read + write email and calendar):
.\scripts\self-host-azure.ps1

# Include shared/delegate mailbox permissions:
.\scripts\self-host-azure.ps1 -IncludeShared

# Include direct send permission:
.\scripts\self-host-azure.ps1 -IncludeSend

# All permissions + custom app name:
.\scripts\self-host-azure.ps1 -AppName "my-outlook-tool" -IncludeSend -IncludeShared
```

The script:
- Installs the Az PowerShell module if needed
- Opens your browser for Azure login
- Creates the app registration with the correct permissions
- Outputs the Client ID you'll need for the next step

> Open [`scripts/self-host-azure.ps1`](../scripts/self-host-azure.ps1) to see exactly what it does. Every permission GUID has a comment explaining the permission name and what it grants.

---

## 3. Install outlook-cli

Choose **one** of the two implementations. They're fully interchangeable — same commands, same config, same token cache.

### Option A: Node.js (easiest to get started)

```bash
# Clone the repository
git clone https://github.com/jeffstall/outlook-cli.git
cd outlook-cli

# Install dependencies
npm install

# Verify it works
node bin/outlook-cli.js --version
```

You'll run commands as `node bin/outlook-cli.js <command>`.

> **Tip:** To use just `outlook-cli` instead of `node bin/outlook-cli.js`, run `npm link` (may need admin/sudo).

### Option B: .NET Native Binary (fastest, no runtime needed)

Pre-built binaries are available for:

| Platform | File |
|---|---|
| Windows x64 | `publish/win-x64/outlook-cli.exe` |
| Windows ARM64 | `publish/win-arm64/outlook-cli.exe` |
| macOS Apple Silicon | `publish/osx-arm64/outlook-cli` |
| Linux x64 | `publish/linux-x64/outlook-cli` |

To build from source:

```bash
# Clone the repository
git clone https://github.com/jeffstall/outlook-cli.git
cd outlook-cli

# Build a native binary for your platform (requires .NET 8 SDK)
# Windows x64:
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64

# macOS:
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r osx-arm64 --self-contained /p:PublishAot=true -o publish/osx-arm64

# Linux:
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r linux-x64 --self-contained /p:PublishAot=true -o publish/linux-x64

# Or build all platforms at once:
./build.ps1 dotnet -Publish -Runtime all
```

The resulting binary is ~10 MB, fully self-contained — no .NET runtime needed on the target machine.

You can also run without publishing (requires .NET 8 SDK on the machine):

```bash
dotnet run --project src/dotnet -- <command>
```

> **Note:** When using `dotnet run`, put `--` before your outlook-cli arguments to separate them from dotnet's own flags.

### Which should I choose?

| | Node.js | .NET Binary |
|---|---|---|
| **Setup effort** | `npm install` | `dotnet publish` (or download binary) |
| **Runtime needed** | Node.js 18+ | Nothing (self-contained) |
| **Startup time** | ~200ms | ~50ms |
| **Binary size** | ~80 MB (with node_modules) | ~10 MB |
| **Best for** | Development, scripting | Production, distribution |

---

## 4. Authenticate Your First Account

Now connect outlook-cli to your Microsoft account.

### Option A: Use the setup script (recommended)

```powershell
# Basic setup — opens browser for Microsoft login:
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID

# Work/school account with specific tenant:
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID -AccountAlias "work" -Tenant "contoso.onmicrosoft.com"

# Force a specific implementation:
.\scripts\self-host-client.ps1 -ClientId YOUR_CLIENT_ID -Implementation dotnet
```

The script auto-detects whether to use Node.js or .NET, handles authentication, and verifies everything works. See [`scripts/self-host-client.ps1`](../scripts/self-host-client.ps1) for the full source.

### Option B: Manual setup

#### On a computer with a web browser (most people):

```bash
# Node.js:
node bin/outlook-cli.js auth login --client-id YOUR_CLIENT_ID

# .NET:
outlook-cli.exe auth login --client-id YOUR_CLIENT_ID
```

This opens your browser. Sign in with your Microsoft account, approve the permissions, and you're done.

#### On a server or VM without a browser:

```bash
outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code
```

This shows a message like:

```
To sign in, use a web browser to open https://microsoft.com/devicelogin
and enter the code ABCD-EFGH to authenticate.
```

Open that URL on **any device** (your phone, another computer), enter the code, and sign in. The CLI will automatically detect the login.

#### Set it permanently (so you don't type the client ID every time):

```bash
# Add a named account with the client ID baked in
outlook-cli account add personal --client-id YOUR_CLIENT_ID

# Then authenticate
outlook-cli auth login --account personal
```

---

## 5. Verify It Works

Run these commands to confirm everything is connected:

```bash
# Check authentication status
outlook-cli auth status
# Should show: Authenticated: ✓ yes

# List your inbox
outlook-cli mail inbox

# View today's calendar
outlook-cli calendar today
```

If you see your emails and calendar events, you're all set!

> **Note:** In the examples below, `outlook-cli` means either `node bin/outlook-cli.js` (Node.js) or `./outlook-cli.exe` (.NET). The commands are identical.

---

## 6. Common Operations

### 📬 Reading Email

```bash
# List your inbox (latest 25 messages)
outlook-cli mail inbox

# Show only unread messages
outlook-cli mail inbox --unread

# Show the latest 10
outlook-cli mail inbox --top 10

# List messages in a specific folder
outlook-cli mail inbox --folder "Sent Items"
outlook-cli mail inbox --folder "Archive"

# Read a specific email (copy the message ID from the inbox list)
outlook-cli mail read MESSAGE_ID

# Read in plain text (strips HTML)
outlook-cli mail read MESSAGE_ID --plain

# Search for emails
outlook-cli mail search "quarterly report"
outlook-cli mail search "from:alice@example.com"
outlook-cli mail search "hasAttachments:true"

# List all your mail folders
outlook-cli mail folders
```

### ✉️ Composing Email

```bash
# Create a draft (does NOT send — saves to Drafts folder)
outlook-cli mail draft --to "bob@example.com" --subject "Hello" --body "Hi Bob!"

# Draft with multiple recipients
outlook-cli mail draft \
  --to "bob@example.com,carol@example.com" \
  --cc "manager@example.com" \
  --subject "Project Update" \
  --body "Here's the latest..."

# Draft from an HTML file
outlook-cli mail draft --to "team@example.com" --subject "Newsletter" --body-file newsletter.html

# Reply to a message
outlook-cli mail reply MESSAGE_ID --body "Thanks for the update!"

# Reply to all
outlook-cli mail reply MESSAGE_ID --body "Acknowledged" --reply-all

# Forward a message
outlook-cli mail forward MESSAGE_ID --to "boss@example.com" --comment "FYI — see below"

# Send a draft (requires Mail.Send permission)
outlook-cli mail send DRAFT_ID
```

### 📁 Organizing Email

```bash
# Move a message to Archive
outlook-cli mail move MESSAGE_ID --folder Archive

# Move to a custom folder
outlook-cli mail move MESSAGE_ID --folder "Project Alpha"

# Flag a message for follow-up
outlook-cli mail flag MESSAGE_ID

# Unflag
outlook-cli mail flag MESSAGE_ID --unflag

# Mark as read
outlook-cli mail mark-read MESSAGE_ID

# Mark as unread
outlook-cli mail mark-read MESSAGE_ID --unread
```

### 📅 Calendar

```bash
# View today's events
outlook-cli calendar today

# View this week
outlook-cli calendar week

# View a date range
outlook-cli calendar range --start 2026-01-15 --end 2026-01-22

# View a specific event
outlook-cli calendar view EVENT_ID

# List all your calendars
outlook-cli calendar list-calendars

# Create an event
outlook-cli calendar create \
  --subject "Team Standup" \
  --start "2026-01-15T09:00:00" \
  --end "2026-01-15T09:30:00" \
  --attendees "alice@example.com,bob@example.com" \
  --location "Conference Room A"
```

### 👥 Contacts

```bash
# Search for a contact
outlook-cli contacts search "Alice Johnson"

# Set up an alias for quick access
outlook-cli contacts alias set alice alice.johnson@example.com

# Now use the alias anywhere
outlook-cli mail draft --to alice --subject "Quick question" --body "..."
```

### 📊 Output Formats

Every command supports multiple output formats:

```bash
# Human-readable text (default)
outlook-cli mail inbox

# JSON (for scripts, piping to jq, or agent integration)
outlook-cli mail inbox --json

# Markdown
outlook-cli mail inbox --format markdown

# HTML (great for saving to a file)
outlook-cli mail inbox --format html --output inbox.html
```

### 📋 JSON Input Files

For complex operations, use a JSON file instead of many flags:

```bash
# Create draft.json:
cat > draft.json << 'EOF'
{
  "to": "bob@example.com,carol@example.com",
  "cc": "manager@example.com",
  "subject": "Weekly Status Report",
  "body": "Here's this week's update...\n\n- Feature A: Complete\n- Feature B: In progress",
  "importance": "high"
}
EOF

# Use it:
outlook-cli mail draft --input draft.json --yes --json
```

---

## 7. Add More Accounts

You can manage multiple email accounts (personal + work, multiple work accounts, etc.):

```bash
# Add a personal Outlook.com account
outlook-cli account add personal --client-id YOUR_CLIENT_ID

# Add a work/school account (with specific tenant)
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com

# Authenticate each account
outlook-cli auth login --account personal
outlook-cli auth login --account work

# Set a default account
outlook-cli account set-default work

# Use a specific account with any command
outlook-cli mail inbox --account personal
outlook-cli mail inbox --account work

# List all accounts
outlook-cli account list
```

> **Tip:** Multiple users in your organization can share the same Client ID. Each person authenticates with their own Microsoft credentials and gets their own private token cache. No one can access anyone else's data.

### Multi-Account Examples

The `--account` (or `-a`) flag selects which account to use for a command. The `--as` flag accesses another user's mailbox via delegate permissions. Here's a complete walkthrough.

#### Default account behavior

When you don't specify `--account`, the default account is used:

```bash
# These are equivalent (assuming "work" is the default account):
outlook-cli mail inbox
outlook-cli mail inbox --account work
```

Check which account is the default:

```bash
outlook-cli account list
#   personal            john@outlook.com
#   work     (default)  john@contoso.com
```

#### Switching between accounts

```bash
# Read personal inbox
outlook-cli mail inbox --account personal

# Read work inbox
outlook-cli mail inbox --account work
# or shorthand:
outlook-cli mail inbox -a work

# Search across accounts (run separately — no cross-account search):
outlook-cli mail search "quarterly report" --account personal
outlook-cli mail search "quarterly report" --account work

# Check calendars for different accounts
outlook-cli calendar today --account personal
outlook-cli calendar today --account work
```

#### Running commands against different accounts

Common multi-account workflows:

```bash
# Draft on work account, check calendar on personal
outlook-cli mail draft --to "alice@contoso.com" --subject "Status" --body "Done." --account work
outlook-cli calendar today --account personal

# Watch mode on a specific account
outlook-cli watch --account work --interval 30

# Authentication status for each account
outlook-cli auth status --account personal
outlook-cli auth status --account work
```

#### Delegate access with `--as`

The `--as` flag lets you access another user's mailbox — if they've granted you delegate permissions. You can combine `--account` and `--as`:

```bash
# Read your manager's inbox using your work credentials
outlook-cli --account work --as manager@contoso.com mail inbox

# Use a contact alias for convenience
outlook-cli contacts alias set boss manager@contoso.com
outlook-cli --account work --as boss mail inbox

# Draft in a shared mailbox
outlook-cli --account work --as shared-team@contoso.com mail draft \
  --to "client@example.com" --subject "Follow-up" --body "..." --yes

# Send a draft on behalf of the shared mailbox
outlook-cli --account work --as shared-team@contoso.com mail send DRAFT_ID --yes

# View a colleague's calendar (if they've shared it with you)
outlook-cli --account work --as boss calendar today
```

#### Node.js vs .NET — same commands

Both implementations accept the same flags:

```bash
# Node.js
node bin/outlook-cli.js mail inbox --account work --as boss

# .NET (published binary)
outlook-cli.exe mail inbox --account work --as boss

# .NET (dotnet run)
dotnet run --project src/dotnet -- mail inbox --account work --as boss
```

> See [MULTI-ACCOUNT.md](MULTI-ACCOUNT.md) for account storage details and [DELEGATE-ACCESS.md](DELEGATE-ACCESS.md) for delegate permission setup.

---

## 8. Configure Permissions

outlook-cli has a configurable permission system that controls what each account is allowed to do. This is stored in `~/.outlook-cli/accounts.json`.

### Basic permission structure

```json
{
  "defaults": {
    "permissions": {
      "allowed": ["User.Read", "Mail.Read", "Mail.ReadWrite", "Calendars.Read", "Calendars.ReadWrite", "offline_access"],
      "forbidden": ["Mail.Send"]
    }
  },
  "accounts": {
    "personal": {
      "clientId": "YOUR_CLIENT_ID",
      "tenant": "common"
    },
    "work": {
      "clientId": "YOUR_CLIENT_ID",
      "tenant": "contoso.onmicrosoft.com",
      "permissions": {
        "allowed": ["+Mail.Send"],
        "send_to": ["team@contoso.com", "reports@contoso.com"]
      }
    }
  },
  "default": "personal"
}
```

### What this means:

- **defaults** — Applied to all accounts. Here, `Mail.Send` is forbidden globally.
- **personal account** — Inherits defaults. Cannot send email.
- **work account** — Adds `Mail.Send` (the `+` prefix overrides the forbidden list), but only to whitelisted recipients (`send_to`).

### Permission modifiers

| Prefix | Meaning | Example |
|---|---|---|
| (none) | Replace the list entirely | `"allowed": ["Mail.Read"]` |
| `+` | Add to parent/default list | `"+Mail.Send"` adds sending capability |
| `-` | Remove from parent/default list | `"-Calendars.ReadWrite"` removes calendar write |

### Parent chains

Accounts can inherit from other accounts:

```json
{
  "accounts": {
    "base": {
      "clientId": "...",
      "permissions": { "allowed": ["Mail.Read", "Calendars.Read"] }
    },
    "power-user": {
      "clientId": "...",
      "parent": "base",
      "permissions": { "allowed": ["+Mail.ReadWrite", "+Calendars.ReadWrite"] }
    }
  }
}
```

The `power-user` account inherits everything from `base` and adds write permissions.

---

## 9. Set Up Watch Mode

Watch mode monitors your mailbox and calendar for changes in real-time.

### Simple watch (one account)

```bash
# Watch for all changes, check every 60 seconds
outlook-cli watch

# Watch every 30 seconds, mail only
outlook-cli watch --interval 30 --no-calendar

# Output as JSON Lines (for piping to scripts/agents)
outlook-cli watch --jsonl
```

### Multi-job watch (rules engine)

For more complex scenarios — watching multiple accounts, filtering specific emails, taking automated actions — create a JSON config file:

```json
{
  "jobs": [
    {
      "name": "urgent-mail",
      "account": "work",
      "schedule": "30s",
      "rules": [
        {
          "conditions": {
            "importance": "high",
            "from": ["boss@contoso.com", "vp@contoso.com"]
          },
          "actions": [
            { "type": "flag" },
            { "type": "move", "folder": "Urgent" }
          ]
        }
      ]
    },
    {
      "name": "newsletter-cleanup",
      "account": "personal",
      "schedule": "5m",
      "rules": [
        {
          "conditions": {
            "from": ["*@newsletter.example.com"],
            "subject_contains": ["unsubscribe", "weekly digest"]
          },
          "actions": [
            { "type": "mark_read" },
            { "type": "move", "folder": "Newsletters" }
          ]
        }
      ]
    }
  ]
}
```

Run it:

```bash
# Run the watch config
outlook-cli watch --config watch-rules.json

# Validate your config without running
outlook-cli watch --config watch-rules.json --validate
```

### Schedule formats

| Format | Example | Meaning |
|---|---|---|
| Duration | `30s`, `5m`, `1h`, `2h30m` | Check every N seconds/minutes/hours |
| Cron | `*/5 * * * *` | Cron expression (every 5 minutes) |
| Time of day | `09:00`, `17:30` | Run once daily at this time |

---

## 10. OpenClaw / NanoClaw Integration

outlook-cli works with AI agent frameworks in two modes:

1. **As a Skill** — The agent invokes outlook-cli commands to read/write email
2. **As a Channel Factory** — outlook-cli watches for incoming email and delivers messages to the agent, turning email into a conversation channel

### Mode 1: Skill (Agent invokes CLI commands)

This is the simpler mode. Your agent (OpenClaw or NanoClaw) runs outlook-cli commands directly to interact with email and calendar.

#### OpenClaw setup

Add the Skill definition to your OpenClaw configuration. The `SKILL.md` file in the `skill/` directory provides the complete reference.

```yaml
# In your OpenClaw agent configuration
skills:
  - name: outlook
    type: cli
    binary: outlook-cli          # or path to the native binary
    description: "Read and manage Microsoft Outlook email and calendar"
```

Key environment variables to set in the agent's environment:

```bash
OUTLOOK_CLI_CLIENT_ID=your-client-id
OUTLOOK_CLI_PASSPHRASE=your-secure-passphrase   # Required in containers
```

The agent can then run commands like:

```bash
# Read inbox
outlook-cli mail inbox --json

# Search for relevant emails
outlook-cli mail search "project alpha" --json

# Draft a reply (agent composes the text)
outlook-cli mail reply MESSAGE_ID --body "Agent-drafted reply..." --yes --json

# Check calendar
outlook-cli calendar today --json
```

> **Security:** By default, the agent can create drafts but not send them. To enable sending, add `Mail.Send` to the account's allowed permissions and configure a `send_to` whitelist (see [Configure Permissions](#8-configure-permissions)).

#### NanoClaw setup

In your NanoClaw container configuration:

```yaml
# Container setup
volumes:
  - ~/.outlook-cli:/root/.outlook-cli    # Persist tokens across restarts

environment:
  OUTLOOK_CLI_CLIENT_ID: "your-client-id"
  OUTLOOK_CLI_PASSPHRASE: "your-secure-passphrase"

# Install outlook-cli in the container
setupCommand: |
  git clone https://github.com/jeffstall/outlook-cli.git /opt/outlook-cli
  cd /opt/outlook-cli && npm install && npm link
```

Add to your agent's `CLAUDE.md`:

```markdown
## Outlook Access

You have access to `outlook-cli` for reading and managing Outlook email and calendar.

Commands (always use --json for structured output, --yes to skip prompts):
- `outlook-cli mail inbox --json` — List inbox
- `outlook-cli mail read MESSAGE_ID --json --plain` — Read a message
- `outlook-cli mail search "query" --json` — Search messages
- `outlook-cli mail draft --to "addr" --subject "subj" --body "text" --yes --json` — Create draft
- `outlook-cli mail reply MESSAGE_ID --body "text" --yes --json` — Reply
- `outlook-cli calendar today --json` — Today's events
- `outlook-cli contacts search "name" --json` — Find contacts
```

#### Initial authentication in containers

Since containers typically don't have a browser, use device code flow:

```bash
# Inside the container (or on host with same ~/.outlook-cli mount)
outlook-cli auth login --device-code --client-id YOUR_CLIENT_ID
```

This shows a code. Open [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin) on any device, enter the code, and sign in. After this one-time setup, the token refreshes automatically.

### Mode 2: Channel Factory (email as a conversation channel)

In this mode, outlook-cli watches for incoming emails and delivers them to the agent as conversation messages. The agent can then read, process, and reply — creating a full email-based conversation channel.

#### How it works

```
Incoming email → outlook-cli watch → Agent receives message → Agent processes
                                                           → Agent replies via outlook-cli skill commands
```

#### Setup with a watch config

Create a `channel.json` watch configuration:

```json
{
  "jobs": [
    {
      "name": "agent-inbox",
      "account": "agent-account",
      "schedule": "30s",
      "rules": [
        {
          "conditions": {},
          "actions": [
            {
              "type": "exec",
              "command": "curl -X POST http://localhost:8080/incoming -H 'Content-Type: application/json' -d '{\"from\": \"{{from}}\", \"subject\": \"{{subject}}\", \"body\": \"{{bodyPreview}}\", \"messageId\": \"{{id}}\"}'"
            }
          ]
        }
      ]
    }
  ]
}
```

#### OpenClaw Channel Factory

Configure OpenClaw to use outlook-cli as a channel connector:

```yaml
# OpenClaw gateway configuration
channels:
  - name: outlook-email
    type: webhook
    endpoint: http://localhost:8080/incoming
    source: outlook-cli

# Start the watch process alongside the gateway
services:
  outlook-watcher:
    command: outlook-cli watch --config channel.json
    restart: always
```

When someone sends an email to the agent's account:
1. `outlook-cli watch` detects the new message
2. It delivers the message to the OpenClaw gateway via webhook
3. OpenClaw routes it to the appropriate agent
4. The agent processes the message and can reply using skill commands:
   ```bash
   outlook-cli mail reply MESSAGE_ID --body "Here's what I found..." --yes --json
   ```

#### NanoClaw Channel Factory

For NanoClaw, use stdout-based delivery (NanoClaw reads the process output):

```yaml
# NanoClaw container config
channels:
  - name: outlook
    type: process
    command: outlook-cli watch --jsonl --account agent-account
    format: jsonl
```

The watch process outputs JSON Lines to stdout. Each line is a change event that NanoClaw interprets as an incoming message.

#### Bidirectional conversation example

Here's the full flow for an email-based AI assistant:

1. **User sends email** to `ai-assistant@contoso.com` with subject "What's on my calendar today?"
2. **outlook-cli watch** detects the new message and delivers it to the agent
3. **Agent receives** the message and decides to check the calendar:
   ```bash
   outlook-cli calendar today --json --account agent-account
   ```
4. **Agent composes a reply** with the calendar summary:
   ```bash
   outlook-cli mail reply MESSAGE_ID \
     --body "Here's your calendar for today:\n\n- 9:00 Team Standup\n- 10:00 Design Review\n- 14:00 1:1 with Manager" \
     --yes --json --account agent-account
   ```
5. **User receives the reply** in their inbox

---

## 11. Rolling Out to Your Team

### Share the Client ID

One App Registration works for your entire organization. Share the Client ID (it's not a secret — it's just an identifier). Each person authenticates with their own Microsoft account.

### Quick setup for your team

Copy the `scripts/` folder (and optionally the pre-built binary) to a file share:

```
\\server\tools\outlook-cli\
├── scripts\
│   ├── self-host-azure.ps1      # Admin runs this once
│   └── self-host-client.ps1     # Each user runs this
├── publish\
│   └── win-x64\
│       └── outlook-cli.exe      # Pre-built native binary
└── README.txt                   # Your Client ID + instructions
```

Then send your team this:

> **Getting started with outlook-cli:**
>
> 1. Open PowerShell and run:
>    ```
>    \\server\tools\outlook-cli\scripts\self-host-client.ps1 -ClientId CLIENT_ID_HERE -RepoPath \\server\tools\outlook-cli
>    ```
> 2. Sign in with your Microsoft account when the browser opens
> 3. That's it! Try: `\\server\tools\outlook-cli\publish\win-x64\outlook-cli.exe mail inbox`
>
> Full guide: `\\server\tools\outlook-cli\docs\self-hosting.md`

### Centralized configuration

For teams, you can distribute a pre-configured `accounts.json`:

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

Have each team member place this in their `~/.outlook-cli/accounts.json`, then run `outlook-cli auth login`.

### Admin consent (work/school accounts)

For Microsoft 365 organizational accounts, an admin may need to grant consent for the app. Go to:

**Entra admin center → Enterprise applications → outlook-cli → Permissions → Grant admin consent**

This is a one-time action that approves the app for all users in the organization.

---

## 12. Troubleshooting

### "AADSTS700016: Application not found"

- Double-check the Client ID matches your app registration
- If using a work account, the app may need to be registered in your organization's tenant

### "redirect_uri does not match"

- Ensure `http://localhost:53847/callback` is set as the redirect URI
- Ensure the platform is **"Mobile and desktop applications"** (not Web)

### "AADSTS65001: consent required"

- First login requires you to click "Accept" on the consent screen
- For work accounts, your admin may need to grant consent (see [Rolling Out](#11-rolling-out-to-your-team))

### "Port 53847 is in use"

- Another program is using that port
- Use `--device-code` instead: `outlook-cli auth login --device-code --client-id YOUR_CLIENT_ID`

### "Could not decrypt token cache"

- The token cache is encrypted with a machine-specific key. If you moved `~/.outlook-cli/` from another machine, re-authenticate: `outlook-cli auth login`
- In containers, set `OUTLOOK_CLI_PASSPHRASE` environment variable to a consistent value

### Device code shows "undefined" or blank

- **"Allow public client flows"** is not enabled in the app registration (Step 2.4, item 7)
- Verify the **Supported account types** includes your account type
- Run with `--verbose` for detailed error output

### "No valid token" errors

- Your token may have expired. Re-authenticate: `outlook-cli auth login`
- If using `offline_access` permission, tokens refresh automatically. Without it, you'll need to re-login periodically.

### Node.js vs .NET gives different results

- Both implementations share the same config and token cache in `~/.outlook-cli/`
- Make sure you're running the latest version of both
- If one works and the other doesn't, try re-authenticating with the working one — the shared cache will be refreshed

### Need more help?

- Check `outlook-cli --verbose` for detailed logging
- Review the docs: `docs/architecture.md`, `docs/usage.md`, `docs/SECURITY.md`
- File an issue: `https://github.com/jeffstall/outlook-cli/issues`
