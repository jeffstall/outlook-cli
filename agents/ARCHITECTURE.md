# Architecture — outlook-cli

## Overview

outlook-cli is a CLI for Microsoft Outlook (email + calendar) via the Microsoft Graph API. It has two complete implementations that share identical behavior, file formats, and configuration:

| Implementation | Location | Framework | Auth Library | CLI Parser |
|---|---|---|---|---|
| **Node.js** (reference) | `src/node/` | ESM, no build step | @azure/msal-node | Commander.js |
| **C# NativeAOT** (optimized) | `src/dotnet/` | .NET 8, AOT compiled | MSAL.NET | System.CommandLine |

Both produce the same CLI interface, same output formats, same error messages, and read/write the same encrypted token caches interchangeably.

## Request Flow — Node.js

```
bin/outlook-cli.js                           ← Entry point (shebang, parseAsync)
  └─ src/node/cli/index.js                   ← Commander.js program, global options
       ├─ src/node/cli/mail.js               ← mail inbox/read/search/draft/send/reply/...
       ├─ src/node/cli/calendar.js            ← calendar today/week/range/view/create
       ├─ src/node/cli/contacts.js            ← contacts search, alias management
       ├─ src/node/cli/auth.js                ← auth login/logout/status
       ├─ src/node/cli/account.js             ← account add/remove/list/set-default
       ├─ src/node/cli/watch.js               ← watch --mode poll/fast-poll/webhook
       ├─ src/node/cli/doctor.js              ← doctor (diagnostics)
       └─ src/node/cli/log.js                 ← log (operation history)
            │
            ▼
       src/node/graph/client.js               ← GraphClient: token management, HTTP, retry
            ├─ src/node/auth/msal-client.js   ← MSAL PublicClientApplication factory
            │   └─ src/node/auth/token-cache.js ← Encrypted ICachePlugin
            │       └─ src/node/security/crypto.js ← AES-256-GCM (PBKDF2-SHA512)
            ├─ src/node/security/token-validator.js ← Defense-in-depth scope check
            ├─ src/node/graph/mail.js         ← Graph /messages endpoints
            ├─ src/node/graph/calendar.js     ← Graph /calendarView endpoints
            ├─ src/node/graph/contacts.js     ← Graph /people, /contacts endpoints
            └─ src/node/graph/delta.js        ← Delta query engine
            │
            ▼
       src/node/output/render.js              ← Format dispatcher (Strategy pattern)
            ├─ src/node/output/formatter.js   ← Text tables
            ├─ src/node/output/markdown.js    ← Markdown tables
            └─ src/node/output/html.js        ← HTML output
```

## Request Flow — C#

```
src/dotnet/Program.cs                        ← Entry point + ALL command handlers
     ├─ src/dotnet/Graph/GraphClient.cs      ← HTTP client, token, retry, pagination
     │   ├─ src/dotnet/Auth/MsalClientFactory.cs  ← MSAL.NET PublicClientApplication
     │   │   └─ src/dotnet/Auth/TokenCacheHelper.cs ← Encrypted cache plugin
     │   │       └─ src/dotnet/Security/CryptoService.cs ← AES-256-GCM
     │   └─ src/dotnet/Security/TokenValidator.cs  ← Scope validation
     ├─ src/dotnet/Graph/MailService.cs       ← Mail endpoints
     ├─ src/dotnet/Graph/CalendarService.cs   ← Calendar endpoints
     ├─ src/dotnet/Graph/ContactsService.cs   ← Contacts endpoints
     ├─ src/dotnet/Accounts/AccountManager.cs ← Account registry
     ├─ src/dotnet/Contacts/AliasManager.cs   ← Alias management
     └─ src/dotnet/Output/OutputFormatter.cs  ← All format rendering
```

## Command Tree

Both implementations expose identical commands:

```
outlook-cli
├─ auth
│  ├─ login [--device-code] [--tenant] [--client-id]
│  ├─ logout
│  └─ status
├─ account
│  ├─ add <alias> --client-id <id> [--tenant]
│  ├─ remove <alias>
│  ├─ list
│  └─ set-default <alias>
├─ mail
│  ├─ inbox [--top N] [--unread] [--folder]
│  ├─ read <id> [--plain] [--html] [--raw]
│  ├─ search <query> [--top N]
│  ├─ folders
│  ├─ draft --to <addr> --subject <subj> --body <body> [--send]
│  ├─ send <draft-id>
│  ├─ reply <id> --body <body> [--all]
│  ├─ forward <id> --to <addr> [--body]
│  ├─ move <id> --folder <name>
│  ├─ flag <id> [--unflag]
│  └─ mark-read <id> [--unread]
├─ calendar
│  ├─ today
│  ├─ week
│  ├─ range --start <date> --end <date>
│  ├─ view <id>
│  ├─ list-calendars
│  └─ create --subject <subj> --start <dt> --end <dt>
├─ contacts
│  ├─ search <query>
│  └─ alias set|remove|list
├─ watch
│  ├─ [--mode poll|fast-poll|webhook]
│  ├─ [--interval N] [--folder] [--no-mail] [--no-calendar]
│  ├─ [--jsonl] [--heartbeat] [--heartbeat-interval N]
│  ├─ [--tunnel cloudflared|ngrok|localtunnel] [--webhook-port N]
│  └─ [--config watches.json] [--validate]
├─ doctor
├─ log [--last N] [--clear]
└─ upgrade
```

Global options on every command: `--account`, `--as`, `--format`, `--json`, `--output`, `--verbose`, `--yes`.

## Key Subsystems

### Authentication

- **MSAL** (Microsoft Authentication Library) handles OAuth2 PKCE flows
- Two auth methods: interactive browser (default) and device code (headless)
- Tokens are cached in encrypted files: `~/.outlook-cli/cache-{alias}.enc`
- Token refresh is automatic via MSAL's built-in refresh token handling
- On 401 from Graph API, the client clears the token cache and retries once

### Encryption (Interoperable)

Both runtimes use identical encryption:
- **Algorithm**: AES-256-GCM
- **Key derivation**: PBKDF2-SHA512, 310,000 iterations
- **Binary format**: `[salt:32][iv:12][authTag:16][ciphertext:*]`
- **Passphrase**: `OUTLOOK_CLI_PASSPHRASE` env var, or auto-derived from `outlook-cli:{user}@{hostname}:{alias}`

A cache file encrypted by Node.js decrypts correctly in C# and vice versa.

### Token Validation (Defense-in-Depth)

`validateTokenScopes()` runs on **every token acquisition**:
1. Checks MSAL result's scopes array
2. Decodes the JWT `scp` claim (work/school accounts)
3. Rejects forbidden scopes (e.g., `Mail.ReadWrite.All`)
4. Personal Microsoft accounts return opaque (non-JWT) tokens — validator handles this gracefully

### Watch Mode (Three Tiers)

| Mode | Mechanism | Latency | Setup |
|---|---|---|---|
| `poll` | Delta queries at 30–60s interval | 30–60s | None |
| `fast-poll` | Adaptive delta queries (5s → 60s backoff) | 5–60s | None |
| `webhook` | Graph push notifications via tunnel | ~1–5s | cloudflared |

Webhook mode architecture:
```
Microsoft Graph ──POST──→ Tunnel (cloudflared) ──→ localhost:PORT ──→ outlook-cli
```

### Output Dispatch (Strategy Pattern)

`render.js` dispatches to format-specific modules. Each module exports functions named after entity types (`mailList`, `mailDetail`, `eventList`, etc.):

```
output(data, 'mailList', options)
  → resolves format (text/json/markdown/html)
  → calls formatter.mailList(data) or markdown.mailList(data), etc.
  → writes to stdout or --output file
```

### Config Resolution (Last Wins)

1. Hardcoded defaults
2. Environment variables (`OUTLOOK_CLI_CLIENT_ID`, etc.)
3. `~/.outlook-cli/config.json` (intentionally overrides env vars)
4. Per-account settings in `accounts.json`
5. CLI flags (always win)

### Delegate Access

`GraphClient.userPath` returns `/me` for the authenticated user or `/users/{email}` when using the `--as` flag. All Graph API modules prepend `userPath` to endpoint paths, enabling shared/delegate mailbox access transparently.

### Shared File Formats

Both implementations read/write identical files in `~/.outlook-cli/`:

| File | Format | Purpose |
|---|---|---|
| `accounts.json` | JSON | Account registry (alias → client ID, tenant, email) |
| `aliases.json` | JSON | Contact aliases (name → email) |
| `config.json` | JSON | Global configuration overrides |
| `cache-{alias}.enc` | Binary | AES-256-GCM encrypted MSAL token cache |
| `delta-{alias}.json` | JSON | Delta query sync tokens for watch mode |
| `outlook-cli.db` | SQLite | Operation logs (Node.js creates, C# reads) |

## Module Patterns — Node.js

- **ESM only** (`"type": "module"`). All imports use `.js` extensions.
- **Named exports only** — no `export default`.
- **Factory functions** for stateful objects: `createGraphClient()`, `createMsalClient()`.
- **Singleton with reset**: `AccountManager` uses `getAccountManager()` / `resetAccountManager()`.

## Module Patterns — C#

- **NativeAOT compatible** — no reflection-based serialization.
- **Source-generated JSON**: `OutlookCliJsonContext` registers all serializable types.
- **All commands in Program.cs** — single-file command registration using System.CommandLine.
- **Service classes** (MailService, CalendarService) are static method collections.
- **GraphClient** accepts pre-serialized `string? bodyJson` (avoids reflection).
