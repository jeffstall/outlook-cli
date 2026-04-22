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
     ├─ src/dotnet/Providers/ProviderFactory.cs  ← Routes "graph" or "bridge" provider
     │   ├─ provider = "graph" (default):
     │   │   ├─ GraphMailProvider.cs          ← Mail via Graph API
     │   │   ├─ GraphCalendarProvider.cs      ← Calendar via Graph API
     │   │   └─ GraphContactsProvider.cs      ← Contacts via Graph API
     │   └─ provider = "bridge":
     │       ├─ BridgeMailProvider.cs         ← Mail via COM Bridge HTTP API
     │       ├─ BridgeCalendarProvider.cs     ← Calendar via COM Bridge
     │       └─ BridgeContactsProvider.cs     ← Contacts via COM Bridge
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

## Request Flow — COM Bridge

When the account is configured with `provider: "bridge"`, the CLI sends
HMAC-authenticated HTTP requests to a bridge server instead of the Graph API:

```
CLI (any OS)                              Bridge Host (Windows)
─────────────                             ─────────────────────
BridgeMailProvider.cs                     src/bridge/Program.cs
  │ POST /api/mail/draft                    │ Security middleware
  │ Authorization: HMAC ts:nonce:sig        │   ├─ Verify HMAC signature
  │────────────────────────────────────────>│   ├─ Check timestamp (±60s)
  │                                         │   ├─ Check nonce (replay)
  │                                         │   └─ Enforce access mode
  │                                         │
  │                                         │ src/bridge/Com/OutlookWrapper.cs
  │                                         │   ├─ STA thread dispatch
  │                                         │   ├─ COM → Outlook.Application
  │                                         │   ├─ MailItem.Subject = ...
  │                                         │   ├─ MailItem.Save()
  │                                         │   └─ Return JSON response
  │   200 { id, subject, ... }              │
  │<────────────────────────────────────────│
```

## Detailed Flow Diagrams

### Inbox Flow (`outlook-cli mail inbox`)

```
  User                bin/outlook-cli.js     cli/index.js        cli/mail.js           graph/client.js         graph/mail.js          output/render.js
   │                       │                     │                    │                      │                      │                      │
   │  $ outlook-cli        │                     │                    │                      │                      │                      │
   │  mail inbox --top 5   │                     │                    │                      │                      │                      │
   │──────────────────────>│                     │                    │                      │                      │                      │
   │                       │  createProgram()    │                    │                      │                      │                      │
   │                       │  program.parseAsync()                   │                      │                      │                      │
   │                       │─────────────────────>                   │                      │                      │                      │
   │                       │                     │  Commander parses  │                      │                      │                      │
   │                       │                     │  global opts:      │                      │                      │                      │
   │                       │                     │  --account,--format│                      │                      │                      │
   │                       │                     │  Routes to mail    │                      │                      │                      │
   │                       │                     │  inbox action      │                      │                      │                      │
   │                       │                     │──────────────────->│                      │                      │                      │
   │                       │                     │                    │  resolveAccount()    │                      │                      │
   │                       │                     │                    │  → alias + config    │                      │                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │  createGraphClient() │                      │                      │
   │                       │                     │                    │─────────────────────>│                      │                      │
   │                       │                     │                    │                      │  acquireTokenSilently │                      │
   │                       │                     │                    │                      │  → MSAL refresh token │                      │
   │                       │                     │                    │                      │  validateTokenScopes()│                      │
   │                       │                     │                    │                      │  → reject forbidden   │                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │  listMessages(client,│                      │                      │
   │                       │                     │                    │    {top:5,folder})   │                      │                      │
   │                       │                     │                    │─────────────────────────────────────────────>│                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │                      │  client.userPath →   │                      │
   │                       │                     │                    │                      │  "/me" or            │                      │
   │                       │                     │                    │                      │  "/users/{email}"    │                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │                      │  GET {userPath}/     │                      │
   │                       │                     │                    │                      │  mailFolders/Inbox/  │                      │
   │                       │                     │                    │                      │  messages?$top=5     │                      │
   │                       │                     │                    │                      │  &$select=id,subject,│                      │
   │                       │                     │                    │                      │  from,receivedDate...│                      │
   │                       │                     │                    │                      │<── Graph API response│                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │<─────────────────────────────────────────────│                      │
   │                       │                     │                    │  messages[] array    │                      │                      │
   │                       │                     │                    │                      │                      │                      │
   │                       │                     │                    │  output(messages,    │                      │                      │
   │                       │                     │                    │    'mailList',options)│                      │                      │
   │                       │                     │                    │─────────────────────────────────────────────────────────────────────>│
   │                       │                     │                    │                      │                      │  resolveFormat()     │
   │                       │                     │                    │                      │                      │  → text|json|md|html │
   │                       │                     │                    │                      │                      │  formatter.mailList()│
   │                       │                     │                    │                      │                      │  → ASCII table       │
   │                       │                     │                    │                      │                      │  writeOutput()       │
   │<──────────────────────────────────────────────────────────────────────────────────────────────────────────────────stdout or --output──│
   │  Formatted mail table │                     │                    │                      │                      │                      │
```

### Auth Login Flow (`outlook-cli auth login`)

```
  User          cli/auth.js          msal-client.js        auth-flows.js            Browser             token-validator.js    token-cache.js
   │                │                      │                     │                      │                      │                   │
   │  auth login    │                      │                     │                      │                      │                   │
   │───────────────>│                      │                     │                      │                      │                   │
   │                │  resolveAccount()    │                     │                      │                      │                   │
   │                │  → alias + config    │                     │                      │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │  createMsalClient()  │                     │                      │                      │                   │
   │                │─────────────────────>│                     │                      │                      │                   │
   │                │                      │  createCachePlugin()│                      │                      │                   │
   │                │                      │────────────────────────────────────────────────────────────────────────────────────────>│
   │                │                      │                     │                      │                      │                   │
   │                │                      │  new PublicClient   │                      │                      │                   │
   │                │                      │  Application(config)│                      │                      │                   │
   │                │<─────────────────────│                     │                      │                      │                   │
   │                │  msalClient          │                     │                      │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │  interactiveLogin(msalClient)              │                      │                      │                   │
   │                │───────────────────────────────────────────>│                      │                      │                   │
   │                │                      │                     │  Generate PKCE       │                      │                   │
   │                │                      │                     │  verifier + challenge│                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │  Start HTTP server   │                      │                   │
   │                │                      │                     │  127.0.0.1:53847     │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │  openBrowser(authUrl) │                      │                   │
   │                │                      │                     │─────────────────────>│                      │                   │
   │                │                      │                     │                      │                      │                   │
   │  User logs in via Microsoft ──────────────────────────────────────────────────────>│                      │                   │
   │  (credentials + MFA)                  │                     │                      │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │  GET /callback?code= │                      │                   │
   │                │                      │                     │<─────────────────────│                      │                   │
   │                │                      │                     │  Microsoft redirects │                      │                   │
   │                │                      │                     │  to localhost with   │                      │                   │
   │                │                      │                     │  authorization code  │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │  acquireTokenByCode()│                      │                   │
   │                │                      │                     │  exchange code +     │                      │                   │
   │                │                      │                     │  PKCE verifier for   │                      │                   │
   │                │                      │                     │  access + refresh    │                      │                   │
   │                │                      │                     │  tokens              │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │  closeServer()       │                      │                   │
   │                │                      │                     │  destroy keep-alive  │                      │                   │
   │                │                      │                     │  connections         │                      │                   │
   │                │<──────────────────────────────────────────│  authResult          │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │  validateTokenScopes(authResult)           │                      │                      │                   │
   │                │──────────────────────────────────────────────────────────────────────────────────────────>│                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │                      │  checkScopes():      │                   │
   │                │                      │                     │                      │  1. MSAL scopes array│                   │
   │                │                      │                     │                      │  2. decodeJwtPayload │                   │
   │                │                      │                     │                      │     → check scp claim│                   │
   │                │                      │                     │                      │  3. Reject forbidden │                   │
   │                │                      │                     │                      │     Mail.ReadWrite.  │                   │
   │                │                      │                     │                      │     All              │                   │
   │                │<─────────────────────────────────────────────────────────────────────────────────────────│                   │
   │                │                      │                     │                      │                      │                   │
   │                │                      │                     │                      │                      │                   │
   │                │  MSAL triggers afterCacheAccess hook       │                      │                      │                   │
   │                │────────────────────────────────────────────────────────────────────────────────────────────────────────────────>│
   │                │                      │                     │                      │                      │  encrypt(cache)   │
   │                │                      │                     │                      │                      │  AES-256-GCM      │
   │                │                      │                     │                      │                      │  → cache-{alias}  │
   │                │                      │                     │                      │                      │    .enc           │
   │<───────────────│  "Login successful"  │                     │                      │                      │                   │
```

### Watch Cycle Flow (`outlook-cli watch`)

```
  cli/watch.js       watcher.js               delta.js              DeltaStore           graph/client.js        stdout/jsonl
   │                    │                        │                      │                      │                    │
   │  startWatcher()    │                        │                      │                      │                    │
   │───────────────────>│                        │                      │                      │                    │
   │                    │  createDeltaStore()     │                      │                      │                    │
   │                    │───────────────────────>│                      │                      │                    │
   │                    │                        │  new DeltaStore()    │                      │                    │
   │                    │                        │─────────────────────>│                      │                    │
   │                    │                        │                      │  Load delta-{alias}  │                    │
   │                    │                        │                      │  .json from disk     │                    │
   │                    │                        │                      │  (or empty on first  │                    │
   │                    │                        │                      │   run)               │                    │
   │                    │<───────────────────────│<─────────────────────│                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  ── INITIAL SYNC (suppressEvents=true) ──    │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  doMailSync()           │                      │                      │                    │
   │                    │  executeDeltaQuery(     │                      │                      │                    │
   │                    │    client,"mail:Inbox", │                      │                      │                    │
   │                    │    initialDeltaUrl,     │                      │                      │                    │
   │                    │    store)               │                      │                      │                    │
   │                    │───────────────────────>│                      │                      │                    │
   │                    │                        │  store.getDeltaLink()│                      │                    │
   │                    │                        │─────────────────────>│  → null (first run)  │                    │
   │                    │                        │                      │                      │                    │
   │                    │                        │  GET {userPath}/mailFolders/Inbox/          │                    │
   │                    │                        │      messages/delta?$select=...             │                    │
   │                    │                        │────────────────────────────────────────────>│                    │
   │                    │                        │                      │                      │  ── Graph API ──   │
   │                    │                        │                      │                      │  returns all items │
   │                    │                        │<────────────────────────────────────────────│                    │
   │                    │                        │                      │                      │                    │
   │                    │                        │  Follow @odata.nextLink pages (max 50)     │                    │
   │                    │                        │  ...                 │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │                        │  Store @odata.deltaLink                    │                    │
   │                    │                        │─────────────────────>│  Persist to          │                    │
   │                    │                        │                      │  delta-{alias}.json  │                    │
   │                    │                        │                      │                      │                    │
   │                    │<───────────────────────│  {changed,removed,   │                      │                    │
   │                    │                        │   isInitialSync:true}│                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  (events suppressed — initial baseline)      │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  ══ POLL LOOP START (interval: 30s/5s) ═════════════════════════════════════════════════  │
   │                    │                        │                      │                      │                    │
   │                    │  interruptibleSleep()   │                      │                      │                    │
   │                    │  (checks abort every 1s │                      │                      │                    │
   │                    │   for responsive Ctrl+C)│                      │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  doMailSync()           │                      │                      │                    │
   │                    │  executeDeltaQuery()    │                      │                      │                    │
   │                    │───────────────────────>│                      │                      │                    │
   │                    │                        │  store.getDeltaLink()│                      │                    │
   │                    │                        │─────────────────────>│  → stored deltaLink  │                    │
   │                    │                        │                      │                      │                    │
   │                    │                        │  GET deltaLink URL   │                      │                    │
   │                    │                        │  (returns ONLY       │                      │                    │
   │                    │                        │   changes since last)│                      │                    │
   │                    │                        │────────────────────────────────────────────>│                    │
   │                    │                        │<────────────────────────────────────────────│                    │
   │                    │                        │                      │                      │                    │
   │                    │                        │  Store new deltaLink │                      │                    │
   │                    │                        │─────────────────────>│  Update delta-       │                    │
   │                    │                        │                      │  {alias}.json        │                    │
   │                    │<───────────────────────│  {changed:[msg1],    │                      │                    │
   │                    │                        │   removed:[],        │                      │                    │
   │                    │                        │   isInitialSync:     │                      │                    │
   │                    │                        │   false}             │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  For each changed item:│                      │                      │                    │
   │                    │  emitEvent('mail.changed', msg1)              │                      │                    │
   │                    │──────────────────────────────────────────────────────────────────────────────────────────>│
   │                    │                        │                      │                      │                    │
   │                    │                        │                      │                      │  text: "📧 New:    │
   │                    │                        │                      │                      │   <subject>"       │
   │                    │                        │                      │                      │  jsonl: {"type":   │
   │                    │                        │                      │                      │   "mail.changed",  │
   │                    │                        │                      │                      │   "data":{...}}    │
   │                    │                        │                      │                      │                    │
   │                    │  (fast-poll: activity → reset to 5s interval) │                      │                    │
   │                    │  (fast-poll: quiet   → backoff ×1.5 to 60s)  │                      │                    │
   │                    │                        │                      │                      │                    │
   │                    │  ── REPEAT POLL LOOP ── (until SIGINT/SIGTERM/AbortSignal) ─────────────────────────────  │
   │                    │                        │                      │                      │                    │
   │                    │  On delta token expired (410 Gone):          │                      │                    │
   │                    │  store.clearDeltaLink() → full re-sync       │                      │                    │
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

## Module Reference — Node.js

### `bin/outlook-cli.js` — Entry Point

The CLI entry point. It imports `createProgram` from `src/node/cli/index.js` and `stampVersion` from `src/node/version.js`, then calls `program.parseAsync(process.argv)` to hand off to Commander.js. A top-level catch wraps the entire invocation, using `formatError()` from `src/node/errors.js` to produce user-friendly messages for any uncaught exception. This file has no dependents — it is invoked directly by Node.js via the shebang line (`#!/usr/bin/env node`). Nothing else imports it.

### `src/node/cli/index.js` — Commander Program Setup

Exports `createProgram()`, which instantiates the Commander.js `Command` object, attaches global options (`--account`, `--as`, `--format`, `--json`, `--output`, `--verbose`, `--yes`), and calls each `register*Commands(program)` function to wire subcommands: `registerMailCommands`, `registerCalendarCommands`, `registerAuthCommands`, `registerWatchCommands`, `registerAccountCommands`, `registerContactsCommands`, `registerDoctorCommands`, `registerLogCommands`, and `registerUpgradeCommands`. It also installs a global pre-action hook that runs startup migrations (e.g., schema upgrades). Depends on all `cli/*.js` subcommand modules. Depended on by `bin/outlook-cli.js`.

### `src/node/cli/mail.js` — Mail Command Handlers

Exports `registerMailCommands(program)`. Registers all mail subcommands: `inbox`, `read`, `search`, `draft`, `send`, `reply`, `forward`, `move`, `flag`, `mark-read`, and `folders`. Each action handler resolves the account via `resolveAccount()`, creates a `GraphClient` via `createGraphClient()`, calls the appropriate function from `graph/mail.js` (e.g., `listMessages`, `getMessage`, `searchMessages`), and passes the result to `output()` from `output/render.js`. Write operations (`draft --send`, `send`, `reply`, `forward`, `move`) require confirmation prompts unless `--yes` is set. Recipient addresses are resolved through `resolveAlias()` from `contacts/aliases.js`. The `--input` flag enables JSON parameter files, with CLI flags always overriding JSON values.

### `src/node/cli/calendar.js` — Calendar Command Handlers

Exports `registerCalendarCommands(program)`. Registers `today`, `week`, `range`, `view`, `list-calendars`, and `create` subcommands. Date ranges are computed relative to the user's local timezone. The `create` subcommand resolves attendee email addresses via alias lookup, requires confirmation, and supports `--input` for JSON parameter files. All commands use `createGraphClient()` for Graph API access and `output()` for rendering. Depends on `graph/calendar.js` for `listEvents`, `getEvent`, `listCalendars`, and `createEvent`.

### `src/node/cli/auth.js` — Auth Command Handlers

Exports `registerAuthCommands(program)`. Registers `login`, `logout`, and `status` subcommands. The `login` handler selects between `interactiveLogin()` and `deviceCodeLogin()` from `auth/auth-flows.js` based on the `--device-code` flag. After login, it calls `validateTokenScopes()` to enforce the forbidden-scope policy. Implements authority auto-retry: if MSAL returns an AADSTS tenant-mismatch error, it automatically retries with the corrected authority (`/consumers` or `/organizations`). The `status` command displays cached account info and token expiry without hitting the network. Depends on `auth/msal-client.js`, `auth/auth-flows.js`, `security/token-validator.js`, and `accounts/manager.js`.

### `src/node/cli/watch.js` — Watch Command Handler

Exports `registerWatchCommands(program)`. Registers the `watch` command with mode (`poll`, `fast-poll`, `webhook`), interval, folder, JSONL, heartbeat, tunnel, and config options. Routes to different watch implementations: `startWatcher()` from `watch/watcher.js` for poll/fast-poll, `startWebhookWatcher()` from `watch/webhook-watcher.js` for webhook mode, or `startWatchManager()` from `watch/manager.js` for config-driven multi-job mode. Validates minimum intervals (30s for poll, 5s for fast-poll) before starting. The `--validate` flag parses and validates a watch config file without starting a watch. Depends on `graph/client.js`, `watch/watcher.js`, `watch/webhook-watcher.js`, `watch/manager.js`, and `watch/config.js`.

### `src/node/graph/client.js` — GraphClient

Exports `createGraphClient(accountAlias, accountConfig, options)` factory function and the `GraphClient` class. The client manages the full HTTP lifecycle for Microsoft Graph API calls: token acquisition via `acquireTokenSilently()` from `msal-client.js`, automatic token refresh with a 60-second safety buffer before expiry, and defense-in-depth scope validation on every token via `validateTokenScopes()`. Provides `get()`, `post()`, `patch()`, and `delete()` methods. Implements retry logic: 401 responses trigger token cache clear + single retry; 429 responses wait for the `Retry-After` header then retry. Supports pagination via `getAll()` which follows `@odata.nextLink`. The `userPath` property returns `/me` or `/users/{email}` for delegate access. Depended on by every command handler and all `graph/*.js` API modules.

### `src/node/graph/mail.js` — Mail Graph API Calls

Exports `listMessages()`, `getMessage()`, `searchMessages()`, `listFolders()`, `createDraft()`, `createReplyDraft()`, `createForwardDraft()`, `moveMessage()`, `flagMessage()`, `markRead()`, and `sendDraft()`. Each function is a thin wrapper that constructs the Microsoft Graph URL with OData query parameters (`$top`, `$select`, `$filter`, `$search`, `$orderby`) and calls `client.get()`, `client.post()`, or `client.patch()`. Draft creation and send are deliberately separate API calls to use minimal permissions — `Mail.ReadWrite` for drafts, `Mail.Send` for sending. All endpoints prepend `client.userPath` for delegate mailbox support. Has no internal dependencies beyond the `GraphClient` instance passed as the first argument.

### `src/node/graph/delta.js` — Delta Query Engine

Exports `executeDeltaQuery()`, `buildMailDeltaUrl()`, `buildCalendarDeltaUrl()`, and `createDeltaStore()`. The `executeDeltaQuery(client, resourceKey, initialDeltaUrl, store)` function drives the Microsoft Graph delta query protocol: it checks the `DeltaStore` for a saved `@odata.deltaLink`, pages through results via `@odata.nextLink` (max 50 pages), stores the final `@odata.deltaLink`, and classifies items into `changed` and `removed` arrays based on the `@removed` property. Delta token expiry (HTTP 410 Gone, 404, or `resyncRequired` error code) triggers automatic fallback to a full sync. The `DeltaStore` class (internal) persists delta tokens to `~/.outlook-cli/delta-{alias}.json` and lazy-loads on first access. `buildMailDeltaUrl()` selects key fields (id, subject, from, receivedDateTime, etc.) and `buildCalendarDeltaUrl()` uses a rolling 30-day window. Depended on by `watch/watcher.js`.

### `src/node/auth/msal-client.js` — MSAL Factory

Exports `createMsalClient()`, `getScopes()`, `getRedirectUri()`, `getRedirectPort()`, and `acquireTokenSilently()`. The `createMsalClient(accountAlias, accountConfig)` factory constructs an MSAL `PublicClientApplication` with the resolved client ID, authority, and an encrypted cache plugin from `token-cache.js`. `acquireTokenSilently()` attempts silent token renewal via refresh tokens, with error classification for re-auth scenarios (interaction required, MFA changed, password expired). `getScopes()` returns the configured permission scopes. `getRedirectUri()` returns `http://127.0.0.1:53847/callback` for the PKCE loopback flow. Depended on by `graph/client.js` and `cli/auth.js`.

### `src/node/auth/token-cache.js` — Encrypted Cache Plugin

Exports `createCachePlugin(accountAlias)`. Returns an MSAL `ICachePlugin` implementation with `beforeCacheAccess` and `afterCacheAccess` hooks. Before access, it reads `~/.outlook-cli/cache-{alias}.enc`, calls `decrypt()` from `security/crypto.js`, and deserializes the token cache into MSAL's in-memory store. After access, it serializes the updated cache, calls `encrypt()`, and writes the binary result back to disk. Decryption failures (wrong passphrase, corrupt file) degrade gracefully: a warning is logged and the cache starts empty, requiring the user to re-authenticate. Depends on `security/crypto.js` and `accounts/manager.js`. Depended on by `auth/msal-client.js`.

### `src/node/security/crypto.js` — AES-256-GCM Encryption

Exports `encrypt()`, `decrypt()`, and `getPassphrase()`. Implements AES-256-GCM authenticated encryption with PBKDF2-SHA512 key derivation (310,000 iterations per OWASP guidelines). Each `encrypt()` call generates a fresh random 32-byte salt and 12-byte IV. The binary format is `[salt:32][iv:12][authTag:16][ciphertext:*]`. `getPassphrase()` reads `OUTLOOK_CLI_PASSPHRASE` from the environment for CI/automation, or auto-derives a machine-specific passphrase from `outlook-cli:{username}@{hostname}:{alias}` for zero-config local use. Uses only the Node.js built-in `crypto` module — no external dependencies. Depended on by `auth/token-cache.js`.

### `src/node/security/token-validator.js` — Scope Checking

Exports `validateTokenScopes()`, `checkScopes()`, and `decodeJwtPayload()`. `validateTokenScopes(authResult)` is called on every token acquisition as defense-in-depth. It performs a two-layer check: (1) inspects the MSAL result's `scopes` array for forbidden scopes, and (2) decodes the JWT `scp` claim from the access token to cross-check granted permissions. `Mail.ReadWrite.All` (application-level access to all mailboxes) is always rejected. `Mail.Send` and `Mail.Send.Shared` are explicitly allowed. Personal Microsoft accounts return opaque (non-JWT) tokens — the validator detects this and falls back to MSAL scopes-array validation only. Has no external dependencies — pure validation logic. Depended on by `graph/client.js` and `cli/auth.js`.

### `src/node/output/render.js` — Output Strategy Dispatcher

Exports `output()`, `render()`, `writeOutput()`, and `resolveFormat()`. The `output(data, entityType, options)` function is the main entry point for all CLI output. It resolves the format from `--format`, `--json`, or defaults to `text`, then dispatches to the appropriate renderer module: `formatter.js` (text), `markdown.js` (markdown), or `html.js` (HTML). JSON format bypasses renderers entirely and serializes the raw data. Each renderer module exports functions named after entity types (`mailList`, `mailDetail`, `eventList`, `eventDetail`, `folderList`, `contactList`, etc.). `writeOutput()` writes to stdout by default or to the file specified by `--output`. Depended on by all `cli/*.js` command handlers.

### `src/node/output/formatter.js` — Text Table Formatter

Exports `mailList()`, `mailDetail()`, `folderList()`, `eventList()`, `eventDetail()`, `calendarList()`, `contactList()`, and `generic()`, plus backward-compatible `format*` aliases. Each function takes a data array or object and returns a formatted ASCII table string. Implements smart date formatting (time-only for today's messages, full date for older ones), column truncation with ellipsis for terminal-width friendliness, and human-readable field summaries (e.g., flag status, read/unread indicators). All functions return strings for compatibility with the render.js dispatcher pattern. Has no external dependencies.

### `src/node/db/database.js` — SQLite Operations Database

Exports `getDatabase()`, `closeDatabase()`, `getDatabaseAt()`, and `CURRENT_SCHEMA_VERSION`. Manages the SQLite database at `~/.outlook-cli/outlook-cli.db` using the `better-sqlite3` driver in WAL mode for concurrent read/write access. Implements schema versioning with migration support — checks the stored version and applies incremental migrations to reach `CURRENT_SCHEMA_VERSION`. The database stores operation logs (via `db/logger.js`), delta state tracking, and cache metadata. Forward-compatibility is protected: if the on-disk schema version exceeds the running code's version, the database refuses to open. Depended on by `db/logger.js` and `cli/log.js`.

### `src/node/config.js` — Config Resolution

Exports `loadConfig()`. Implements the three-layer config resolution strategy: (1) hardcoded defaults for all settings, (2) environment variables (`OUTLOOK_CLI_CLIENT_ID`, `OUTLOOK_CLI_TENANT`, etc.), (3) `~/.outlook-cli/config.json` file. Config file values intentionally override environment variables via `Object.assign` ordering — this is by design, so persistent user preferences in the file take precedence over transient env vars. Per-account settings in `accounts.json` and CLI flags are applied at higher layers by the command handlers. Depends on `fs` and `path` only. Depended on by `accounts/manager.js` and `graph/client.js`.

## Module Patterns — Node.js

- **ESM only** (`"type": "module"`). All imports use `.js` extensions.
- **Named exports only** — no `export default`.
- **Factory functions** for stateful objects: `createGraphClient()`, `createMsalClient()`.
- **Singleton with reset**: `AccountManager` uses `getAccountManager()` / `resetAccountManager()`.

## Module Patterns — C#

- **NativeAOT compatible** — no reflection-based serialization.
- **Source-generated JSON**: `OutlookCliJsonContext` registers all serializable types.
- **All commands in Program.cs** — single-file command registration using System.CommandLine 2.0.5 (stable).
- **Service classes** (MailService, CalendarService) are static method collections.
- **GraphClient** accepts pre-serialized `string? bodyJson` (avoids reflection).

## How to Trace a Bug

### "mail inbox returns no results"

1. **Check `cli/mail.js` option parsing.** Is `--folder` set to a non-default folder? Commander.js may silently accept a misspelled folder name like `--folder "Inbx"` without error. Add `--verbose` to see the resolved options object. Verify `--top` is not set to `0`.

2. **Check `graph/client.js` token acquisition.** Run with `--verbose` to see whether `acquireTokenSilently()` succeeded. If the token is expired and refresh fails, the client clears the cache and retries once — but if re-auth is required (interaction_required), it throws. Check stderr for auth errors. Verify the account alias resolves correctly via `resolveAccount()`.

3. **Check `graph/mail.js` URL construction.** With `--verbose`, inspect the actual Graph API URL being requested. Key things to verify: (a) `client.userPath` is `/me` for own account or `/users/{email}` for delegate, (b) the folder name is URL-encoded correctly, (c) `$top`, `$select`, and `$filter` parameters are present. A common issue: the `--unread` flag adds `$filter=isRead eq false` which returns empty if all messages are read.

4. **Check `output/render.js` rendering.** If the Graph API returned data but the screen is blank, the issue is in the output layer. Verify by adding `--json` to see raw data. If JSON shows messages but text format is empty, check that `formatter.mailList()` handles the response shape (it expects `value` array from Graph API). Also check `--output` — if set, output goes to a file, not stdout.

### "auth login hangs"

1. **Check `cli/auth.js` flow selection.** Which flow was selected? Without `--device-code`, it defaults to `interactiveLogin()`. With `--device-code`, it uses `deviceCodeLogin()`. Add `--verbose` to confirm. If using device code, check the pre-flight diagnostic output — it hits the `/devicecode` endpoint directly to catch misconfiguration before MSAL's own flow starts.

2. **Check `msal-client.js` initialization.** Did `createMsalClient()` complete? If the account alias doesn't exist in `accounts.json`, or if the client ID is invalid, MSAL construction itself can fail. Check that `createCachePlugin()` in `token-cache.js` didn't hang on disk I/O (e.g., locked `cache-{alias}.enc` file).

3. **Check `auth-flows.js` server startup.** For interactive login, `interactiveLogin()` starts an HTTP server on `127.0.0.1:53847`. Common hang causes: (a) port 53847 is already in use by another process or a previous interrupted login, (b) the browser failed to open — `openBrowser()` uses platform-specific commands (`start` on Windows, `open` on macOS, `xdg-open` on Linux) and fails silently if none work, (c) the Microsoft login page redirects to the wrong URL. Check if the server is listening: `curl http://127.0.0.1:53847/` should respond.

4. **Check server cleanup.** After the auth code is received, `closeServer(server)` must destroy keep-alive connections. On Node.js 18.2+, it uses `server.closeAllConnections()`. On older versions, lingering keep-alive connections prevent the server from closing, which keeps the process alive indefinitely. The 5-minute safety timeout in `interactiveLogin()` will eventually fire, but the process appears hung until then.

### "watch mode misses events"

1. **Check `watcher.js` poll interval.** Is the interval too long for the expected responsiveness? Default poll mode uses 30–60 second intervals. If you need sub-30-second detection, use `--mode fast-poll` which starts at 5 seconds and backs off to 60 seconds when quiet. Verify the actual interval with `--verbose` output.

2. **Check `delta.js` delta token state.** Is the delta token stale or missing? If `executeDeltaQuery()` receives a 410 Gone or `resyncRequired` error, it clears the token and does a full re-sync. The first sync after token expiry is `isInitialSync=true`, which means events are suppressed (this is by design — to avoid flooding). If events were created and deleted between polls, they won't appear in the delta response at all.

3. **Check `delta-{alias}.json` persistence.** Open `~/.outlook-cli/delta-{alias}.json` and verify the resource key exists (e.g., `"mail:Inbox"`). If the file is empty `{}` or missing, every poll cycle starts a full sync and suppresses events. Check file permissions — if the file is read-only or the directory is not writable, `DeltaStore.setDeltaLink()` will silently fail to persist, causing repeated full syncs.

4. **Check event emission vs. rendering.** Events may be emitted by `emitEvent()` in `watcher.js` but not visible. In text mode, events print to stdout with emoji prefixes (📧). In JSONL mode, each event is a single JSON line. If stdout is being piped or buffered, events may not appear immediately. Try `--heartbeat` to verify the output stream is flowing — heartbeat events (`sync.status` type) print at regular intervals regardless of mail activity. Also verify `--no-mail` or `--no-calendar` flags aren't accidentally suppressing the events you expect.

### "C# and Node.js produce different output"

1. **Compare `--json` output from both implementations.** Run the same command with `--json` flag using both the Node.js and C# binaries. The JSON output should be identical since both forward the raw Microsoft Graph API response. If JSON differs, the issue is in Graph API request construction — compare the URL, `$select` fields, and `$orderby` parameters between `graph/mail.js` (Node.js) and `Graph/MailService.cs` (C#).

2. **Check `OutputFormatter.cs` vs `formatter.js` for the entity type.** Each entity type has a dedicated rendering function in both implementations. Compare `OutputFormatter.FormatMailList()` in C# with `mailList()` in `formatter.js`. Common divergences: column widths, truncation thresholds, and the set of fields displayed. The Node.js formatter uses dynamic terminal width; the C# formatter may use a fixed width.

3. **Check date formatting.** Date rendering is a frequent source of divergence. Node.js uses JavaScript's `Date` object and Intl formatters. C# uses `DateTime` and `DateTimeOffset` with format strings. Timezone handling differs: Node.js may show local timezone by default while C# may show UTC unless explicitly converted. Compare the raw `receivedDateTime` from `--json` output with what each formatter displays.

4. **Check field name mapping in Graph response parsing.** Microsoft Graph returns camelCase JSON properties (`receivedDateTime`, `bodyPreview`, `isRead`). Node.js accesses these directly as JavaScript object properties. C# deserializes via source-generated JSON in `OutlookCliJsonContext`, which maps to PascalCase C# properties. If a new Graph API field was added to the Node.js implementation but not to the C# `JsonSerializable` types, it will be silently dropped during deserialization. Check that both implementations select the same `$select` fields in their Graph API requests.

### Quick Reference: Symptom → Layer

| Symptom | Likely Layer | Start Here |
|---|---|---|
| "Error: messageId is required" | CLI parsing | `src/node/cli/mail.js` or `Program.cs` — option/argument wiring |
| "Network error: ..." | HTTP client | `src/node/graph/client.js` or `GraphClient.cs` — fetch/HttpClient error handling |
| "No valid token for account X" | Authentication | `src/node/auth/msal-client.js` — `acquireTokenSilently()` returns null |
| "Forbidden scope detected" | Token validation | `src/node/security/token-validator.js` — scope whitelist |
| Wrong data in output | Graph API or formatter | Compare raw `--json` output vs formatted output |
| Watch mode misses events | Delta queries | `src/node/graph/delta.js` — delta token handling |
| C# works, Node.js doesn't (or vice versa) | Implementation gap | Compare the specific command handler in both |

### General Debugging Tools

```bash
# See what the CLI is doing internally
outlook-cli mail inbox --account test --verbose

# See raw Graph API response (bypass formatter)
outlook-cli mail inbox --account test --json

# Recent operations
outlook-cli log --last 20

# Correlation trace (if an operation ID is shown in error)
outlook-cli log search --correlation-id abc123
```

If a bug appears in one runtime but not the other, the issue is in the implementation layer (not the architecture). Check the mapping table in `agents/MAKING-CHANGES.md` to find the corresponding files.

## Version Compatibility Matrix

| Component | Minimum | Tested/Recommended | Notes |
|-----------|---------|-------------------|-------|
| **Node.js** | 18.0 | 20+ | ESM, fetch API, crypto.subtle required |
| **.NET SDK** | 10.0 | 10.0+ (global.json uses `latestMajor` roll-forward) | NativeAOT publish target; projects target `net10.0` |
| **Windows** | 10 (1903+) | 11 23H2, Server 2022 | COM Bridge requires desktop session |
| **Outlook** | Desktop (classic) 2019+ | Microsoft 365 (classic) | Bridge only — New Outlook and web NOT supported |
| **Exchange** | Online (Microsoft 365) | Microsoft 365 E3/E5 | Graph API and COM both require Exchange Online or on-premises 2019+ |
| **PowerShell** | 7.0 | 7.4+ | Build scripts, bridge management |

### What's NOT Supported

- **Outlook (new)** — The new Outlook app does not expose the COM API. Bridge requires classic Outlook
- **macOS/Linux + Bridge** — COM Bridge requires Windows + Outlook Desktop. Graph API works on all platforms
- **Session 0 (Windows services)** — COM requires an interactive desktop. Bridge must run in a user session, not as a Windows service
- **.NET Framework** — The project targets .NET 8.0+ only. No .NET Framework support

## Skill & Channel Architecture

outlook-cli integrates with AI agent platforms via **skills** (what the agent can do) and **channels** (how the agent receives events).

### Skill Definition

Skills are defined in `SKILL.md` files that serve as system prompts for the agent:

```
skill/
  openclaw/
    SKILL.md          ← OpenClaw skill definition (agent instructions)
    setup.ps1/.sh     ← One-line setup scripts
    gateway.ps1/.sh   ← JSONL event channel for real-time notifications
  nanoclaw/
    SKILL.md          ← NanoClaw skill definition
    setup.ps1/.sh     ← Container setup (device code auth)
    gateway.ps1/.sh   ← JSONL event channel
```

`SKILL.md` contains:
- YAML frontmatter with metadata (name, description, required binaries, OS compatibility)
- Structured command reference organized by service (Email, Calendar, OneDrive, Contacts)
- Token-efficient reading strategies
- Workflow patterns (multi-step agent tasks)
- Error handling reference

### Channel Protocol (JSONL)

Gateway scripts emit events as **JSONL** (one JSON object per line) to stdout:
- Status/diagnostic messages go to **stderr** (never stdout)
- Each line is a self-contained JSON event from `outlook-cli watch --jsonl`
- Calendar events are included by default (use `--no-calendar` to disable)
- Supports webhook mode (near-instant, requires cloudflared) and fast-poll mode (5-10s latency)

### Supported Platforms

| Platform | Skill Path | Channel | Windows | Linux/macOS |
|----------|-----------|---------|---------|-------------|
| OpenClaw | `skill/openclaw/` | process (JSONL stdout) | ✓ | ✓ |
| NanoClaw | `skill/nanoclaw/` | process (JSONL stdout) | ✓ | ✓ |
