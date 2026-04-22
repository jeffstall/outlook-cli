# outlook-cli Demo Scripts

Interactive PowerShell scripts that teach you the basics of `outlook-cli` — a CLI for
Microsoft Outlook (email + calendar) via the Microsoft Graph API.

## Prerequisites

1. **Node.js 20+** — [nodejs.org](https://nodejs.org/)
2. **Install dependencies** — run `npm install` in the repository root
3. **Azure app registration** — see [docs/AZURE-SETUP.md](../docs/AZURE-SETUP.md) for setup
4. **Authenticate** — run `outlook-cli auth login --client-id YOUR_CLIENT_ID`

## Scripts

| Script | Description | Standalone? |
|---|---|---|
| `01-setup-account.ps1` | First-time login, account alias, verification | ✅ Yes |
| `02-list-inbox.ps1` | List inbox in text, JSON, and markdown formats | ✅ Yes |
| `03-read-email.ps1` | Read emails with various display options | ✅ Yes |
| `04-simple-reply.ps1` | Create a reply draft (safe — does not send) | ✅ Yes |
| `05-template-reply.ps1` | Markdown templates with variable substitution | Requires template feature |
| `06-calendar-today.ps1` | View calendar events and date ranges | ✅ Yes |
| `07-boss-watcher.ps1` | Watch mode with rules and automated actions | Advanced — uses watch config |

## How to Run

```powershell
# From the repository root:
.\demo\01-setup-account.ps1

# Or from the demo directory:
cd demo
.\02-list-inbox.ps1
```

Each script sets `$CLI = "outlook-cli"` at the top. Change this to match your binary
path if needed (e.g., `$CLI = "node bin/outlook-cli.js"` for the Node.js implementation
or `$CLI = ".\dist\outlook-cli.exe"` for the C#/NativeAOT build).

## Templates

The `templates/` directory contains sample markdown email templates:

- **`meeting-followup.md`** — Post-meeting summary with action items
- **`weekly-update.md`** — Weekly status report for teams

These are used by `05-template-reply.ps1` and can be adapted for your own workflows.

## Learn More

- **[WALKTHROUGH.md](WALKTHROUGH.md)** — Step-by-step tutorial that parallels each script
- **[docs/usage/](../docs/usage/)** — Full command reference
- **[docs/WATCH-MODE.md](../docs/WATCH-MODE.md)** — Watch mode deep-dive
