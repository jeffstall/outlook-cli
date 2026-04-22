# Mail Commands

All email operations: reading, searching, composing, replying, forwarding, organizing, and sending.

Every mail command accepts [global options](README.md#global-options) (`--account`, `--as`, `--format`, `--json`, `--output`, `--verbose`).

Commands that list messages (`inbox`, `search`, `drafts`) assign
[short IDs](README.md#short-ids) that can be used in place of full Graph IDs in subsequent
commands. Short IDs are account-aware — the account that listed them is automatically applied
when you reference a short ID (unless you pass `--account` explicitly).

---

## `mail inbox`

List messages from a mail folder. By default shows the 25 most recent messages in your Inbox, newest first. Each message gets a short numeric ID for use in subsequent commands.

```bash
outlook-cli mail inbox
outlook-cli mail inbox --top 10
outlook-cli mail inbox --unread
outlook-cli mail inbox --folder "Sent Items"
outlook-cli mail inbox --json
```

**Pagination** — for mailboxes with thousands of messages:
```bash
outlook-cli mail inbox --top 50                # First 50 messages
outlook-cli mail inbox --page next             # Next page of 50
outlook-cli mail inbox --page next             # Page 3...
outlook-cli mail inbox --page prev             # Go back to page 2
outlook-cli mail inbox --skip 100 --top 25     # Jump to messages 101-125
```

Page state is saved in `~/.outlook-cli/page-state.json` between invocations. Each command (`mail inbox`, `mail search`) maintains its own cursor so they don't interfere with each other.

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Maximum number of messages to return. Microsoft Graph supports up to 1000 per request. | 25 |
| `--skip <n>` | Skip the first N messages (offset-based pagination). | 0 |
| `--page <direction>` | Page navigation: `next` to advance one page, `prev` to go back. Uses saved cursor from the last invocation. | — |
| `--unread` | Show only unread messages. Filters by `isRead eq false` in the Graph API. | Show all |
| `--folder <name>` | Mail folder to list. Use the display name: `Inbox`, `Sent Items`, `Drafts`, `Archive`, `Deleted Items`, `Junk Email`, or any custom folder you've created. | `Inbox` |
| `--input <file>` | Load options from a JSON file. Use `-` for stdin. CLI flags override JSON values. | — |

**Example output (text):**
```
#       From                           Subject                              Date
─────────────────────────────────────────────────────────────────────────────────────
1    ●  alice@example.com              Quarterly Report                     09:30 AM
2       bob@example.com                Meeting Notes                        Yesterday
3       carol@example.com              Project Update                       Apr 12

3 message(s) — use N with read, reply, forward, move, flag, mark-read, send
```

The `●` indicator marks unread messages. The footer reminds you that short IDs work with subsequent commands.

**Example output (JSON):**
```bash
outlook-cli mail inbox --json --top 2
```
```json
[
  {
    "id": "AQMkADAwATMwMAEx...",
    "subject": "Quarterly Report",
    "from": {
      "emailAddress": { "name": "Alice Johnson", "address": "alice@example.com" }
    },
    "receivedDateTime": "2026-01-15T09:30:00Z",
    "isRead": false,
    "importance": "normal",
    "hasAttachments": false
  }
]
```

JSON output includes all fields from the Graph API response. Use `jq` to extract specific data:

```bash
# Get all unread subjects
outlook-cli mail inbox --unread --json | jq '.[].subject'

# Get the full message ID of the first result (for scripting)
outlook-cli mail inbox --json | jq -r '.[0].id'
```

---

## `mail read <messageId>`

Read the full content of a specific message. The `messageId` can be a
[short ID](README.md#short-ids) from the last `inbox`, `search`, or `drafts` command, or a
full Microsoft Graph message ID.

```bash
outlook-cli mail read 1                  # Short ID from last inbox/search
outlook-cli mail read 1 --plain          # Plain text instead of HTML
outlook-cli mail read 1 --body-preview   # Just the ~255 char preview
outlook-cli mail read 1 --truncate 500   # Truncate body to 500 chars
outlook-cli mail read AQMkADAwATMw...    # Full Graph ID (for scripts)
outlook-cli mail read 1 --json           # Full message as JSON
```

| Option | Description | Default |
|---|---|---|
| `--plain` | Request the plain-text body from Graph API instead of HTML. Not all messages have a plain-text version; Graph may return an empty body. | HTML body |
| `--body-preview` | Show only the body preview (~255 characters) instead of the full body. Useful for scanning large HTML emails without rendering the full content. | Full body |
| `--truncate <chars>` | Truncate the body to the specified number of characters. Shows a notice with the full body length. Useful for large emails (newsletters, marketing emails with embedded HTML/CSS). | No truncation |
| `--attachments` | Include attachment details (name, size, type, inline status) in the output. When using `--json`, attachments are automatically included if the message has them. | Not included |
| `--input <file>` | Load options from a JSON file. | — |

**Example output (text):**
```
────────────────────────────────────────────────────────────
From:    Alice Johnson <alice@example.com>
To:      you@outlook.com
Subject: Quarterly Report
Date:    Wed, Jan 15, 2026, 09:30 AM
Read:    no
Attachments: yes
ID:      AQMkADAwATMwMAEx...
────────────────────────────────────────────────────────────
Hi team,

Please find attached the Q4 quarterly report...
```

**With `--attachments`:**
```
────────────────────────────────────────────────────────────
From:    Alice Johnson <alice@example.com>
To:      you@outlook.com
Subject: Quarterly Report
Date:    Wed, Jan 15, 2026, 09:30 AM
Read:    no
Attachments: yes
  📎 Q4-Report-2025.pdf (2.4 MB)
  📎 summary-chart.png (145.0 KB) [inline]
ID:      AQMkADAwATMwMAEx...
────────────────────────────────────────────────────────────
```

The header block always shows From, To, Subject, Date, Read status, and the full Graph ID. When `--attachments` is used, each attachment is listed with its name, size, and whether it's an inline image (embedded in the email body via CID reference).

---

## `mail search <query>`

Search messages using Microsoft Graph's `$search` syntax. Results are ranked by relevance, and each gets a short numeric ID (overwriting any IDs from a previous `inbox` or `search`).

```bash
outlook-cli mail search "quarterly report"
outlook-cli mail search "from:alice"
outlook-cli mail search "subject:meeting"
outlook-cli mail search "hasAttachments:true"
outlook-cli mail search "from:alice subject:budget" --top 5
outlook-cli mail search "received>=2026-01-01" --json
```

**Pagination** — for searches with many results:
```bash
outlook-cli mail search "from:newsletter" --top 10         # First 10 results
outlook-cli mail search "from:newsletter" --page next      # Next page
outlook-cli mail search "from:newsletter" --skip 20        # Jump to result 21+
```

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Maximum number of results. | 25 |
| `--skip <n>` | Skip the first N results (offset-based pagination). | 0 |
| `--page <direction>` | Page navigation: `next` or `prev`. Uses saved cursor from the last search invocation. | — |
| `--input <file>` | Load options from a JSON file. | — |

**Search syntax** (Microsoft Graph KQL):
- `"keyword"` — searches subject, body, and other text fields
- `from:alice` — messages from a specific sender
- `subject:report` — subject line contains "report"
- `hasAttachments:true` — only messages with attachments
- `received>=2026-01-01` — received on or after a date
- Combine with spaces: `from:alice subject:budget hasAttachments:true`

**Example output:**
```
#       From                           Subject                              Date
─────────────────────────────────────────────────────────────────────────────────────
1       alice@example.com              Q4 Quarterly Report                  Jan 15
2       alice@example.com              Q3 Quarterly Report                  Oct 12

2 message(s) — use N with read, reply, forward, move, flag, mark-read, send
```

**Note:** After searching, `mail read 1` reads the first **search result**, not inbox
message 1. Short IDs always point to the most recent listing. See
[Short IDs](README.md#short-ids).

---

## `mail folders`

List all mail folders with unread counts and total message counts.

```bash
outlook-cli mail folders
outlook-cli mail folders --json
```

| Option | Description | Default |
|---|---|---|
| `--input <file>` | Load options from a JSON file. | — |

**Example output (text):**
```
Folder                         Unread   Total    ID
────────────────────────────────────────────────────────────────────────────────────────
Archive                        0        0        AQMkADAwATMwMAEx...
Deleted Items                  0        18       AQMkADAwATMwMAEx...
Drafts                         0        0        AQMkADAwATMwMAEx...
Inbox                          2        45       AQMkADAwATMwMAEx...
Junk Email                     0        0        AQMkADAwATMwMAEx...
Sent Items                     0        120      AQMkADAwATMwMAEx...
```

The folder names shown here are what you pass to `--folder` in other commands: `outlook-cli mail inbox --folder "Sent Items"`.

---

## `mail attachments <messageId>`

List all attachments on a message. Shows name, size, content type, and whether the attachment is inline (embedded in the HTML body, e.g., images referenced by CID).

```bash
outlook-cli mail attachments 1              # Short ID from last inbox/search
outlook-cli mail attachments 1 --json       # Full metadata as JSON (includes attachment IDs)
```

**Example output (text):**
```
Attachments:
────────────────────────────────────────────────────────────────────────────────
Name                                Size         Type                      Inline
────────────────────────────────────────────────────────────────────────────────
Q4-Report-2025.pdf                  2.4 MB       application/pdf           no
summary-chart.png                   145.0 KB     image/png                 yes

2 attachment(s)
```

To download an attachment, copy the attachment ID from the JSON output and use `mail download-attachment`.

---

## `mail download-attachment <messageId> <attachmentId>`

Download a specific attachment to a local file. The attachment ID comes from `mail attachments --json`.

```bash
# Get attachment IDs first
outlook-cli mail attachments 1 --json | jq '.[].id'

# Download to current directory
outlook-cli mail download-attachment 1 "AAMkADAwATMw..."

# Download to a specific directory
outlook-cli mail download-attachment 1 "AAMkADAwATMw..." --output-dir ./downloads
```

| Option | Description | Default |
|---|---|---|
| `--output-dir <dir>` | Directory to save the downloaded file. Created if it doesn't exist. | `.` (current directory) |

The file is saved with its original filename. If a file with the same name already exists, it will be overwritten.

---

## `mail draft`

Create a draft message in the Drafts folder. The draft is **not sent** unless you also pass `--send` or later run `mail send`.

```bash
# Simple draft
outlook-cli mail draft --to "bob@example.com" --subject "Hello" --body "Hi Bob!" --yes

# HTML body from a file (content type auto-detected from .html extension)
outlook-cli mail draft --to "bob@example.com" --subject "Report" --body-file report.html --yes

# Multiple recipients with CC
outlook-cli mail draft --to "bob@example.com,carol@example.com" --cc "dave@example.com" --subject "Team Update" --body "See attached" --yes

# From a JSON template
outlook-cli mail draft --input draft-template.json --yes --json

# Draft and send immediately
outlook-cli mail draft --to "bob@example.com" --subject "Quick note" --body "Done!" --yes --send

# Draft with file attachments
outlook-cli mail draft --to "bob@example.com" --subject "Report" --body "See attached" --attach report.pdf --attach chart.png --yes
```

| Option | Description | Default |
|---|---|---|
| `--to <emails>` | Recipient email addresses, comma-separated. Contact aliases also work if configured. | Required |
| `--subject <text>` | Subject line. | Required |
| `--body <text>` | Body text, inline. For longer content, use `--body-file`. | — |
| `--body-file <path>` | Read body from a file. Takes priority over `--body`. If the file extension is `.html` or `.htm`, the content type is automatically set to HTML. | — |
| `--body-content-type <type>` | Body content type: `Text` or `HTML`. Usually auto-detected from `--body-file` extension. | `Text` |
| `--cc <emails>` | CC recipients, comma-separated. | — |
| `--bcc <emails>` | BCC recipients, comma-separated. | — |
| `--importance <level>` | Message importance: `low`, `normal`, or `high`. | `normal` |
| `--attach <file...>` | Attach one or more files to the draft. Can be specified multiple times. Files up to 3MB are attached inline; larger files require upload sessions (not yet automated). MIME type is auto-detected from file extension. | — |
| `--send` | Send the draft immediately after creating it. Equivalent to `mail draft` followed by `mail send`. | — |
| `--yes` | Skip the confirmation prompt. Required for non-interactive use (scripts, agents). | Prompt |
| `--input <file>` | Load all parameters from a JSON file. CLI flags override JSON values. | — |

**Output:** On success, prints a confirmation with the draft's short ID and send instructions:
```
✅ Draft created: 1
   To send: outlook-cli mail send 1 --yes
```

If `--json` is used, outputs the full draft message object from the Graph API.

---

## `mail drafts`

List messages in the Drafts folder with pagination. Each draft gets a short numeric ID,
just like `mail inbox`.

```bash
outlook-cli mail drafts
outlook-cli mail drafts --top 10
outlook-cli mail drafts --skip 5 --top 5
outlook-cli mail drafts --json
```

| Option | Description | Default |
|---|---|---|
| `--top <n>` | Maximum number of drafts to return. | 25 |
| `--skip <n>` | Skip the first N drafts (offset-based pagination). | 0 |
| `--input <file>` | Load options from a JSON file. | — |

**Example output (text):**
```
#       To                             Subject                              Date
─────────────────────────────────────────────────────────────────────────────────────
1       bob@example.com                Quarterly Report                     09:30 AM
2       carol@example.com              Meeting Notes                        Yesterday

2 draft(s) — use N with read, send, delete
```

**Typical workflow — create, review, and send a draft:**
```bash
outlook-cli mail draft --to "bob@example.com" --subject "Report" --body "See attached" --yes
# → ✅ Draft created: 1

outlook-cli mail drafts              # List all drafts
outlook-cli mail read 1              # Review the draft
outlook-cli mail send 1 --yes        # Send it
```

---

## `mail reply <messageId>`

Reply to a message. Creates and sends a reply (or reply-all with `--all`).

```bash
outlook-cli mail reply 1 --body "Thanks for the update!" --yes
outlook-cli mail reply 1 --all --body "Noted, thanks everyone." --yes
outlook-cli mail reply 1 --body-file response.html --body-content-type HTML --yes
```

| Option | Description | Default |
|---|---|---|
| `--body <text>` | Reply body text. | Required (or `--body-file`) |
| `--body-file <path>` | Read reply body from a file. Takes priority over `--body`. | — |
| `--body-content-type <type>` | Body content type: `Text` or `HTML`. | `Text` |
| `--all` | Reply to all recipients (sender + To + CC). Without this, replies only to the sender. | Reply to sender |
| `--yes` | Skip confirmation prompt. | Prompt |
| `--input <file>` | Load options from a JSON file. | — |

The `messageId` can be a [short ID](README.md#short-ids) or a full Graph ID.

---

## `mail forward <messageId>`

Forward a message to one or more recipients.

```bash
outlook-cli mail forward 1 --to "carol@example.com" --yes
outlook-cli mail forward 1 --to "carol@example.com,dave@example.com" --comment "FYI — see below" --yes
outlook-cli mail forward 1 --to "carol@example.com" --body-file note.html --body-content-type HTML --yes
```

| Option | Description | Default |
|---|---|---|
| `--to <emails>` | Forward recipients, comma-separated. | Required |
| `--comment <text>` | Comment to include above the forwarded message. | — |
| `--body-file <path>` | Read comment from a file. Takes priority over `--comment`. | — |
| `--body-content-type <type>` | Comment content type: `Text` or `HTML`. | `Text` |
| `--yes` | Skip confirmation prompt. | Prompt |
| `--input <file>` | Load options from a JSON file. | — |

---

## `mail move <messageId>`

Move a message to a different folder.

```bash
outlook-cli mail move 1 --folder Archive --yes
outlook-cli mail move 1 --folder "Deleted Items" --yes
outlook-cli mail move 3 --folder "Project/Active" --yes
```

| Option | Description | Default |
|---|---|---|
| `--folder <name>` | Destination folder name (display name, not ID). Use `mail folders` to see available names. For nested folders, use the full path. | Required |
| `--yes` | Skip confirmation prompt. | Prompt |
| `--input <file>` | Load options from a JSON file. | — |

---

## `mail flag <messageId>`

Flag or unflag a message for follow-up.

```bash
outlook-cli mail flag 1            # Flag message 1
outlook-cli mail flag 1 --unflag   # Remove the flag
```

| Option | Description | Default |
|---|---|---|
| `--unflag` | Remove the flag instead of setting it. | Set flag |
| `--input <file>` | Load options from a JSON file. | — |

Flagging does not require `--yes` — it's a non-destructive operation.

---

## `mail mark-read <messageId>`

Mark a message as read or unread.

```bash
outlook-cli mail mark-read 1              # Mark as read
outlook-cli mail mark-read 1 --unread     # Mark as unread
```

| Option | Description | Default |
|---|---|---|
| `--unread` | Mark as unread instead of read. | Mark as read |
| `--input <file>` | Load options from a JSON file. | — |

---

## `mail send <messageId>`

Send a draft message. The `messageId` must be a draft — sending an already-sent message returns an error.

```bash
outlook-cli mail send 1 --yes        # Send draft using short ID
outlook-cli mail send AQMkAD... --yes  # Send using full ID (for scripts)
```

| Option | Description | Default |
|---|---|---|
| `--yes` | Skip the "are you sure?" confirmation. Required for non-interactive use. | Prompt |
| `--input <file>` | Load options from a JSON file. | — |

**Typical workflow:**
```bash
# 1. Create a draft
outlook-cli mail draft --to "bob@example.com" --subject "Report" --body "See attached" --yes
# → ✅ Draft created: 1

# 2. Review it (optional)
outlook-cli mail drafts
outlook-cli mail read 1

# 3. Send it
outlook-cli mail send 1 --yes
```

Or use `--send` on `mail draft` to skip the two-step process:
```bash
outlook-cli mail draft --to "bob@example.com" --subject "Quick" --body "Done!" --yes --send
```

---

## Common Workflows

### Read and reply to latest email
```bash
outlook-cli mail inbox --top 5     # See recent messages
outlook-cli mail read 1            # Read the first one
outlook-cli mail reply 1 --body "Got it, thanks!" --yes
```

### Search, read, and archive
```bash
outlook-cli mail search "quarterly report"    # Find messages
outlook-cli mail read 1                       # Read the best match
outlook-cli mail move 1 --folder Archive --yes  # Archive it
```

### Script-safe workflow (using JSON + full IDs)
```bash
# Get the latest unread message ID
MSG_ID=$(outlook-cli mail inbox --unread --top 1 --json | jq -r '.[0].id')

# Read it
outlook-cli mail read "$MSG_ID" --json | jq '.body.content'

# Reply
outlook-cli mail reply "$MSG_ID" --body "Acknowledged" --yes

# Mark as read
outlook-cli mail mark-read "$MSG_ID"
```

### Multi-account workflow
```bash
# List messages from two different accounts
outlook-cli mail inbox --account work        # IDs 1-25 remember "work" account
outlook-cli mail inbox --account personal    # IDs 1-25 now remember "personal" account

# Read a message — the stored account is used automatically
outlook-cli mail read 1                      # Reads from "personal" (last listing)

# Override the stored account if needed
outlook-cli mail read 1 --account work       # Explicitly use "work" account
```

### Bulk operations
```bash
# Flag all unread messages
for id in $(outlook-cli mail inbox --unread --json | jq -r '.[].id'); do
    outlook-cli mail flag "$id"
done
```

### Working with attachments
```bash
# List inbox, find message with attachments
outlook-cli mail inbox                        # Look for 📎 indicator
outlook-cli mail read 3 --attachments         # See attachment details

# List attachments to get IDs
outlook-cli mail attachments 3 --json         # Get attachment IDs

# Download a specific attachment
ATT_ID=$(outlook-cli mail attachments 3 --json | jq -r '.[0].id')
outlook-cli mail download-attachment 3 "$ATT_ID" --output-dir ./downloads

# Send a message with attachments
outlook-cli mail draft --to "bob@example.com" --subject "Files" \
    --body "Here are the files" --attach report.pdf --attach image.png --yes
```

---

## `mail delete <messageId>`

Delete a message (soft-delete). The message is moved to Deleted Items. If it's already in Deleted Items, it is permanently deleted.

```bash
outlook-cli mail delete 1 --yes
```

| Option | Description | Default |
|---|---|---|
| `--yes` | Skip the "are you sure?" confirmation. | Prompt |
| `--input <file>` | Load options from a JSON file. | — |
