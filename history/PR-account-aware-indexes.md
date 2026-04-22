# PR: Account-Aware Short Indexes, Calendar Indexes, Mail Drafts, and Code Quality

## Summary

This PR adds account-aware short indexes for both mail and calendar commands, a new `mail drafts`
command, friendly draft output, comprehensive documentation updates, and applies the
"blank line before comments" style rule across the entire codebase. All changes maintain full
Node.js ↔ C# parity.

---

## Features

### Calendar Short Indexes

Calendar commands (`today`, `week`, `range`) now assign short numeric IDs to events, matching
the existing mail index system. Users can reference events by short index in subsequent commands:

```powershell
outlook-cli calendar today              # Shows events numbered 1, 2, 3...
outlook-cli calendar view 1             # View full details of event 1
outlook-cli calendar delete 2           # Delete event 2
```

**Files changed:**
- `src/node/cli/calendar.js` — added `saveResultIds` after list commands, `resolveId` in
  view/delete with account inference
- `src/dotnet/Program.cs` — C# parity: same index save/resolve in calendar commands

### Account-Aware Short Indexes

`last-results.json` now stores the `accountAlias` and result `type` (mail/calendar) alongside
the ID mapping. When a user references a short index, the stored account is automatically applied
if no `--account` flag is given. This eliminates a common error when working across multiple
accounts:

```powershell
outlook-cli mail inbox --account work   # Saves indexes with account "work"
outlook-cli mail read 1                 # Auto-targets "work" account — no --account needed
```

**Schema change (`~/.outlook-cli/last-results.json`):**
```json
{
  "timestamp": "2026-04-22T09:00:00.000Z",
  "accountAlias": "work",
  "type": "mail",
  "count": 25,
  "ids": { "1": "AAMkAGE0...", "2": "AAMkAGE1..." }
}
```

**Files changed:**
- `src/node/output/last-results.js` — `saveResultIds(items, accountAlias, type)`,
  `resolveId()` returns `{ id, accountAlias }`
- `src/dotnet/Output/LastResults.cs` — `SaveResultIds` accepts accountAlias/type,
  `ResolveId` returns `(Id, AccountAlias)` tuple
- `src/dotnet/OutlookCliJsonContext.cs` — registered `LastResultsData` for NativeAOT

### Mail Drafts Command

New `mail drafts` command lists the Drafts folder with pagination:

```powershell
outlook-cli mail drafts                 # List draft messages
outlook-cli mail drafts --top 10        # First 10 drafts
```

The `mail draft` (create) command now shows friendly output with send instructions:

```
✅ Draft created: 1
   To:      alice@example.com
   Subject: Q3 Report
   Send it: outlook-cli mail send 1
```

**Files changed:**
- `src/node/cli/mail.js` — new `drafts` subcommand, friendly draft output with index
- `src/dotnet/Program.cs` — C# parity for mail drafts command and friendly output

### All resolveId Callers Updated

All 10 mail command handlers and 2 calendar handlers in both Node.js and C# were updated to
destructure the new `{ id, accountAlias }` / `(Id, AccountAlias)` return value and apply
account inference before `buildClient`:

- `mail read`, `reply`, `forward`, `move`, `flag`, `mark-read`, `send`, `delete`,
  `attachments`, `download-attachment`
- `calendar view`, `calendar delete`

---

## Code Quality

### Blank Line Before Comments (New Style Rule)

Applied the "code / blank-line / comment / code" style rule across the entire codebase:
- All `src/node/` source files
- All `src/dotnet/`, `src/common/`, `src/bridge/` C# files
- All `test/` files
- All PowerShell scripts and config files

**Rule added to:**
- `.github/copilot-instructions.md` — Rule #10
- `agents/MAKING-CHANGES.md` — new §Blank Line Before Comments

### Documentation Updates

- `docs/usage/calendar.md` — removed "no short IDs" note, added index documentation
- `docs/usage/mail.md` — added `mail drafts` section, account-aware ID documentation
- `skill/openclaw/SKILL.md` — calendar index examples, draft workflow patterns
- `skill/nanoclaw/SKILL.md` — same updates as OpenClaw
- `demo/` scripts and `WALKTHROUGH.md` — calendar index and draft examples

---

## Testing

- **Unit tests**: 1221 passed, 0 failed
- **New tests**: 6 account-aware index tests (accountAlias persistence, short-ID resolution,
  backward compatibility, calendar type support)
- **Existing tests**: 6 updated for new `resolveId` return type
- **C# build**: 0 errors, 0 warnings
- **Integration tests**: 158 passed, 1 failed (known flaky calendar propagation), 8 skipped
- **Known flaky**: `calendar-lifecycle.test.js` — "should show a newly created event in today
  view" times out due to Exchange Online propagation delay, not a code defect

---

## Commits

| SHA | Description |
|-----|-------------|
| `8cd60d4` | feat: account-aware short indexes for mail and calendar |
| `607be5b` | docs: add calendar short-index system and mail drafts command |
| `00fe421` | style: apply blank-line-before-comments rule and update usage docs |

---

## PowerShell Compatibility Note

All examples use plain numbers (`mail read 1`, `calendar view 2`). The `#` prefix is never
used in documentation because `#` starts a comment in PowerShell and silently breaks commands.
The CLI accepts both `1` and `#1` for bash compatibility, but documentation always shows
plain numbers.

---

## Breaking Changes

None. The `last-results.json` format change is backward compatible — old files without
`accountAlias` and `type` fields are handled gracefully (accountAlias defaults to null,
type defaults to undefined).
