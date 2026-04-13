# Delegate Access & Contact Aliases

## Overview

`outlook-cli` supports two related features for working with multiple users:

1. **Contact Aliases** — Short names for email addresses (e.g., `fred` → `freddie@outlook.com`)
2. **Delegate Access** — Read, draft, and send on behalf of another user's mailbox

## Contact Aliases

Aliases are local shortcuts stored in `~/.outlook-cli/aliases.json`. They work in any command that accepts email addresses.

### Managing Aliases

```bash
# Create or update an alias
outlook-cli contacts alias set fred freddie@outlook.com
outlook-cli contacts alias set wilma wilma@outlook.com
outlook-cli contacts alias set boss ceo@company.com

# List all aliases
outlook-cli contacts alias list

# Remove an alias
outlook-cli contacts alias remove fred
```

### Using Aliases

Aliases work anywhere an email is expected — `--to`, `--cc`, `--bcc`, `--attendees`, and `--as`:

```bash
# Draft using aliases instead of full emails
outlook-cli mail draft --to fred --subject "Hey!" --body "How's it going?"

# Mix aliases and full emails
outlook-cli mail draft --to fred,wilma,barney@outlook.com --subject "Dinner"

# Calendar events with alias attendees
outlook-cli calendar create --subject "Standup" --start "2025-01-15T09:00" --end "2025-01-15T09:30" --attendees fred,wilma

# Delegate access with alias
outlook-cli --as fred mail inbox
```

## Delegate Access

Delegate access lets you read another user's mailbox, create drafts, and send on their behalf — if they've granted you permission in Outlook.

### Prerequisites

1. **The mailbox owner must grant you delegate access** in Outlook:
   - Outlook Desktop: File → Account Settings → Delegate Access → Add
   - Outlook Web: Settings → Mail → Shared mailboxes → Add
   - Exchange Admin Center: Recipient → Mailboxes → Delegation

2. **Your App Registration must have shared permissions** (see [AZURE-SETUP.md](./AZURE-SETUP.md)):
   - `Mail.Read.Shared`
   - `Mail.ReadWrite.Shared`
   - `Mail.Send.Shared`
   - `Calendars.Read.Shared`

3. **Re-authenticate** after adding new permissions:
   ```bash
   outlook-cli auth logout --account myaccount
   outlook-cli auth login --account myaccount --device-code
   ```

### Reading Another User's Mail

```bash
# Read fred's inbox (using alias)
outlook-cli --as fred mail inbox

# Read fred's inbox (using full email)
outlook-cli --as freddie@outlook.com mail inbox

# Read a specific message in fred's mailbox
outlook-cli --as fred mail read <message-id>

# Search fred's mail
outlook-cli --as fred mail search "quarterly report"

# List fred's mail folders
outlook-cli --as fred mail folders
```

### Drafts and Sending On Behalf Of

```bash
# Create a draft in fred's mailbox
outlook-cli --as fred mail draft --to wilma --subject "Meeting notes" --body "..." --yes

# Send an existing draft on behalf of fred
# (Recipients will see "Sent by you on behalf of fred")
outlook-cli --as fred mail send <draft-message-id> --yes
```

> **Security note:** `mail send` is **only** available with `--as` (delegate mode). Sending from your own account is intentionally disabled. The `Mail.Send.Shared` permission is entirely separate from `Mail.Send` — having one does NOT grant the other.

### Calendar Delegate Access

```bash
# View fred's calendar
outlook-cli --as fred calendar today
outlook-cli --as fred calendar week

# View fred's calendars
outlook-cli --as fred calendar list-calendars
```

### Contacts Delegate Access

```bash
# Search fred's contacts
outlook-cli --as fred contacts search "John"
```

## How It Works

The `--as <email-or-alias>` flag changes the Graph API path from `/me/...` to `/users/{email}/...`. Microsoft Graph handles permission enforcement — if you don't have delegate access, you'll get a `403 Forbidden` error.

## Multiple Accounts + Delegates

Combine `--account` and `--as` for full control:

```bash
# Using work account to access fred's mailbox
outlook-cli --account work --as fred mail inbox

# Using personal account to access boss's calendar
outlook-cli --account personal --as boss calendar today
```

## Security Model

| Capability | Status | Notes |
|---|---|---|
| Read own mail | ✅ Allowed | `Mail.Read` scope |
| Read delegate mail | ✅ Allowed | `Mail.Read.Shared` + owner permission |
| Draft in own mailbox | ✅ Allowed | `Mail.ReadWrite` scope |
| Draft in delegate mailbox | ✅ Allowed | `Mail.ReadWrite.Shared` + owner permission |
| Send from own account | ❌ Blocked | `Mail.Send` is NEVER requested |
| Send on behalf of delegate | ✅ Allowed | `Mail.Send.Shared` + owner permission |
| Read delegate calendar | ✅ Allowed | `Calendars.Read.Shared` + owner permission |

The key security insight: `Mail.Send` and `Mail.Send.Shared` are **completely separate** Microsoft Graph permissions. `Mail.Send.Shared` can only send on behalf of someone who has explicitly granted you delegate access. It cannot send as yourself.
