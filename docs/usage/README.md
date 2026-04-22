# Command-Line Reference

Exhaustive reference for every outlook-cli command, option, and output format. Each command group has its own page with detailed examples.

## Command Groups

| Command | Page | Description |
|---|---|---|
| [`mail`](mail.md) | [mail.md](mail.md) | Read, search, compose, reply, forward, organize email |
| [`calendar`](calendar.md) | [calendar.md](calendar.md) | View and create calendar events |
| [`contacts`](contacts.md) | [contacts.md](contacts.md) | Search contacts and manage aliases |
| [`auth`](auth.md) | [auth.md](auth.md) | Login, logout, check authentication status |
| [`account`](account.md) | [account.md](account.md) | Add, remove, list, and configure accounts |
| [`watch`](watch.md) | [watch.md](watch.md) | Real-time notifications for mail and calendar changes |
| [`diagnostics`](diagnostics.md) | [diagnostics.md](diagnostics.md) | Doctor, operation logs, upgrade |
| [Errors](errors.md) | [errors.md](errors.md) | Error codes, Graph API errors, and troubleshooting |

## Global Options

These options work on **every** command:

| Option | Description | Default |
|---|---|---|
| `-a, --account <alias>` | Use a specific account instead of the default. The alias must match one configured via `account add`. | Default account |
| `--as <email>` | Access another user's mailbox as a delegate. Requires shared mailbox permissions in Microsoft 365. See [DELEGATE-ACCESS.md](../DELEGATE-ACCESS.md). | Own mailbox |
| `--format <type>` | Output format: `text`, `json`, `markdown`, or `html`. Text is a human-readable table; JSON is structured for scripts and agents; markdown and HTML are for embedding. | `text` |
| `--json` | Shorthand for `--format json`. Equivalent to `--format json` but faster to type. | — |
| `--output <file>` | Write output to a file instead of stdout. Works with any format. Creates the file if it doesn't exist; overwrites if it does. | stdout |
| `--verbose` | Print detailed internal information: token acquisition, HTTP requests, retry attempts. Useful for debugging but noisy for normal use. | off |
| `-V, --version` | Print the version number and exit. | — |
| `-h, --help` | Show help for the current command and exit. Works at any level: `outlook-cli --help`, `outlook-cli mail --help`, `outlook-cli mail draft --help`. | — |

### `--input <file>` (Per-Command)

Most commands (mail, calendar, contacts) accept `--input <file>` to load parameters from a JSON file. Use `-` for stdin. **CLI flags always override JSON values.** This is useful for scripting, templates, or complex messages:

```bash
# Load draft parameters from a file
outlook-cli mail draft --input draft.json --yes

# Pipe JSON from another command
echo '{"to":"bob@example.com","subject":"Hi","body":"Hello"}' | outlook-cli mail draft --input - --yes

# CLI flags override JSON — this changes the subject even if draft.json has one
outlook-cli mail draft --input draft.json --subject "New Subject" --yes
```

See [JSON-INPUT.md](../JSON-INPUT.md) for the complete schema for each command.

## Short IDs

When you run a listing command — `mail inbox`, `mail search`, `mail drafts`, `calendar today`,
`calendar week`, or `calendar range` — outlook-cli assigns each result a short numeric ID
(1, 2, 3, ...) displayed in the left column. You can use these short IDs anywhere a message or
event ID is accepted:

```
$ outlook-cli mail inbox
#       From                           Subject                              Date
─────────────────────────────────────────────────────────────────────────────────────
1       alice@example.com              Quarterly Report                     09:30 AM
2       bob@example.com                Meeting Notes                        Yesterday
3       carol@example.com              Project Update                       Apr 12

$ outlook-cli mail read 1          # ✓ Reads "Quarterly Report"
$ outlook-cli mail reply 2 --body "Thanks!"  # ✓ Replies to "Meeting Notes"
$ outlook-cli mail move 3 --folder Archive   # ✓ Moves "Project Update"
```

Calendar commands work the same way:
```
$ outlook-cli calendar today
#     Time             Subject                        Location
────────────────────────────────────────────────────────────────────────────
1     09:00 - 09:30    Team Standup                   Conference Room A
2     10:00 - 11:00    Design Review                  Teams Meeting

$ outlook-cli calendar view 1      # ✓ Views "Team Standup"
$ outlook-cli calendar delete 2    # ✓ Deletes "Design Review"
```

### Account-Aware Short IDs

Short IDs remember which account listed them. When you use a short ID, the stored account is
automatically applied — no need to pass `--account` again:

```bash
outlook-cli mail inbox --account work       # IDs remember "work"
outlook-cli mail inbox --account personal   # IDs now remember "personal"
outlook-cli mail read 1                     # Reads from "personal" automatically
outlook-cli mail read 1 --account work      # Override: explicitly use "work"
```

This also works across mail and calendar:
```bash
outlook-cli calendar today --account work   # Calendar IDs remember "work"
outlook-cli calendar view 1                 # Views from "work" automatically
```

### How It Works

The mapping from short IDs to full Microsoft Graph IDs (which look like `AQMkADAwATMw...`) is
stored in `~/.outlook-cli/last-results.json`. This file is **overwritten entirely** every time a
list command runs. Both the Node.js and C# implementations read and write the same file format.
Each entry also stores the account alias it was listed from, enabling account-aware lookups.

### The Clobber Problem

Because `last-results.json` is a single global file, **any list command in any terminal window overwrites it**:

```bash
$ outlook-cli mail inbox            # IDs 1-7 map to inbox messages
$ outlook-cli mail read 1           # ✓ Reads first inbox message

$ outlook-cli mail search "meeting" # IDs 1-3 now map to SEARCH results!
$ outlook-cli mail read 1           # ⚠ Reads first SEARCH result, not inbox #1
```

This is by design — short IDs are for quick interactive use in one terminal, not durable references.

### When to Use Full Graph IDs

- **Scripts and automation**: Extract the full ID from `--json` output: `outlook-cli mail inbox --json | jq '.[0].id'`
- **Multi-window workflows**: If you switch between terminals, the short IDs may not point where you expect
- **CI/CD pipelines**: Never rely on `last-results.json` in automated environments

### Scope

Short IDs work with both **mail** and **calendar** commands. Any listing command (`mail inbox`,
`mail search`, `mail drafts`, `calendar today`, `calendar week`, `calendar range`) assigns
short IDs that can be used in subsequent commands.

## Output Formats

All commands support four output formats via `--format` or `--json`:

| Format | Flag | Best For | Example |
|---|---|---|---|
| Text | `--format text` (default) | Terminal reading, human use | Formatted tables with aligned columns |
| JSON | `--format json` or `--json` | Scripts, agents, `jq` piping | Structured objects with all fields |
| Markdown | `--format markdown` | Documentation, agent rendering | Markdown tables |
| HTML | `--format html` | Embedding in web pages, saving | Full HTML with styles |

```bash
outlook-cli mail inbox                                    # text (default)
outlook-cli mail inbox --json                             # JSON
outlook-cli mail inbox --format markdown                  # markdown
outlook-cli mail inbox --format html --output inbox.html  # HTML to file
```

JSON output includes all fields from the Microsoft Graph API response. Text output shows a curated subset optimized for readability. When building integrations, always use `--json`.

## Delegate Access

Use `--as <email>` on any command to access another user's mailbox. This requires shared mailbox or delegate permissions configured in Microsoft 365:

```bash
outlook-cli mail inbox --as shared@example.com
outlook-cli calendar today --as colleague@example.com
outlook-cli mail draft --to "bob@example.com" --subject "Hi" --body "Hello" --as shared@example.com
```

If you don't have permission, you'll get a 403 error with a clear message. See [DELEGATE-ACCESS.md](../DELEGATE-ACCESS.md) for setup instructions.

## Related Documentation

- [self-hosting.md](../self-hosting.md) — Complete setup guide from zero
- [AZURE-SETUP.md](../AZURE-SETUP.md) — Azure app registration
- [SECURITY.md](../SECURITY.md) — Security model and permissions
- [MULTI-ACCOUNT.md](../MULTI-ACCOUNT.md) — Multi-account configuration
- [DELEGATE-ACCESS.md](../DELEGATE-ACCESS.md) — Delegate access setup
- [WATCH-MODE.md](../WATCH-MODE.md) — Watch mode deep dive (rules engine, delta tokens, webhooks)
- [JSON-INPUT.md](../JSON-INPUT.md) — JSON input file schemas
- [DIAGNOSTICS.md](../DIAGNOSTICS.md) — Deep dive on logs, telemetry, SQLite
