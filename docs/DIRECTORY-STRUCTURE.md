# Project Directory Structure

Complete directory layout for both the Node.js reference implementation and the C# NativeAOT implementation.

## Top-Level Layout

```
outlook-cli/
├── agents/                        # Agent documentation (AI agent reference)
│   ├── README.md                  # Quick start for agents
│   ├── ARCHITECTURE.md            # System architecture, request flows, module map
│   ├── BUILDING.md                # How to build, test, publish — both runtimes
│   ├── MAKING-CHANGES.md          # How to make code changes, keep Node.js + C# in sync
│   ├── TESTING.md                 # Test infrastructure, patterns, writing new tests
│   ├── REAL-WORLD-VALIDATION.md   # Verify changes beyond unit tests
│   └── COMMON-PITFALLS.md         # Mistakes that cause real bugs — read first
│
├── bin/                           # CLI entry points
│   └── outlook-cli.js             # Node.js entry point (#!/usr/bin/env node)
│
├── src/
│   ├── node/                      # Node.js reference implementation
│   │   ├── cli/                   # CLI command definitions (Commander.js)
│   │   │   ├── index.js           # Program setup, global options, command registration
│   │   │   ├── auth.js            # auth login/logout/status
│   │   │   ├── account.js         # account add/remove/list/set-default
│   │   │   ├── mail.js            # mail inbox/read/search/draft/reply/forward/move/flag/send
│   │   │   ├── calendar.js        # calendar today/week/range/view/create/list-calendars
│   │   │   ├── contacts.js        # contacts search, alias set/remove/list
│   │   │   ├── watch.js           # watch command (--mode poll/fast-poll/webhook)
│   │   │   ├── doctor.js          # doctor (diagnostics)
│   │   │   ├── upgrade.js         # upgrade (schema migration)
│   │   │   └── log.js             # log (operation history)
│   │   │
│   │   ├── auth/                  # Authentication layer
│   │   │   ├── msal-client.js     # MSAL PublicClientApplication factory, scopes
│   │   │   ├── auth-flows.js      # Interactive (PKCE) and device code flows
│   │   │   └── token-cache.js     # Encrypted MSAL token cache plugin
│   │   │
│   │   ├── graph/                 # Microsoft Graph API wrappers
│   │   │   ├── client.js          # HTTP client: auth, retry, rate-limit, pagination
│   │   │   ├── mail.js            # Mail endpoints
│   │   │   ├── calendar.js        # Calendar endpoints
│   │   │   ├── contacts.js        # Contacts search (People API + personal)
│   │   │   └── delta.js           # Delta query engine for watch mode
│   │   │
│   │   ├── watch/                 # Watch/event system
│   │   │   ├── watcher.js         # Poll/fast-poll orchestrator, event emission
│   │   │   ├── webhook-watcher.js # Webhook mode orchestrator
│   │   │   ├── webhook-server.js  # Local HTTP server for Graph notifications
│   │   │   ├── subscription.js    # Graph subscription create/renew/delete
│   │   │   ├── tunnel.js          # Tunnel abstraction (cloudflared/ngrok/localtunnel)
│   │   │   ├── config.js          # Multi-job watch config parser
│   │   │   ├── rules.js           # Rule-based condition matching
│   │   │   ├── actions.js         # Action executor (move, flag, exec, channel)
│   │   │   ├── schedule.js        # Cron/duration/time-of-day parser
│   │   │   └── manager.js         # Multi-job watch orchestrator
│   │   │
│   │   ├── accounts/              # Multi-account management
│   │   │   └── manager.js         # Account registry (add/remove/list/default)
│   │   │
│   │   ├── contacts/              # Contact aliases
│   │   │   └── aliases.js         # Alias CRUD + resolution (name → email)
│   │   │
│   │   ├── security/              # Defense-in-depth security
│   │   │   ├── crypto.js          # AES-256-GCM encrypt/decrypt (PBKDF2-SHA512)
│   │   │   ├── token-validator.js # JWT scope validation (reject forbidden scopes)
│   │   │   └── permissions.js     # Configurable permission system
│   │   │
│   │   ├── output/                # Output formatting (Strategy pattern)
│   │   │   ├── render.js          # Format dispatcher (text/json/markdown/html)
│   │   │   ├── formatter.js       # Text table formatter
│   │   │   ├── markdown.js        # Markdown table formatter
│   │   │   ├── html.js            # HTML formatter
│   │   │   └── last-results.js    # Save/resolve result IDs for piping
│   │   │
│   │   ├── db/                    # Operation logging (SQLite)
│   │   │   ├── database.js        # SQLite WAL mode, migration system
│   │   │   └── logger.js          # Correlation-ID-based operation logging
│   │   │
│   │   ├── telemetry/             # Optional telemetry
│   │   │   └── collector.js       # Ring buffer + SQLite persistence
│   │   │
│   │   ├── config.js              # Config loading (env → file → defaults)
│   │   ├── config-schema.js       # Schema validation + versioning
│   │   ├── errors.js              # Typed error classes (NetworkError, GraphApiError, etc.)
│   │   ├── input.js               # JSON input file loading + CLI merge
│   │   └── version.js             # Version tracking
│   │
│   └── dotnet/                    # C# NativeAOT implementation
│       ├── OutlookCli.csproj      # .NET 8 project file (NativeAOT, no reflection)
│       ├── OutlookCliJsonContext.cs # Source-generated JSON serialization
│       ├── Program.cs             # Entry point + ALL command handlers
│       ├── Auth/                  # Authentication (mirrors src/node/auth/)
│       │   ├── MsalClientFactory.cs
│       │   ├── AuthFlows.cs
│       │   └── TokenCacheHelper.cs
│       ├── Graph/                 # Graph API (mirrors src/node/graph/)
│       │   ├── GraphClient.cs
│       │   ├── MailService.cs
│       │   ├── CalendarService.cs
│       │   └── ContactsService.cs
│       ├── Security/              # Security (mirrors src/node/security/)
│       │   ├── CryptoService.cs
│       │   └── TokenValidator.cs
│       ├── Accounts/              # Account management
│       │   └── AccountManager.cs
│       ├── Contacts/              # Alias management
│       │   └── AliasManager.cs
│       ├── Output/                # Output formatting
│       │   └── OutputFormatter.cs
│       ├── Database/              # SQLite operations logging
│       │   └── OperationsDb.cs
│       └── Errors/                # Typed exceptions
│           └── OutlookCliException.cs
│
│   └── bridge/                    # COM Bridge server (Windows-only)
│       ├── Microsoft.M365Tool.Bridge.csproj # ASP.NET Core, NOT NativeAOT
│       ├── Program.cs             # HTTP server, API routes, security middleware
│       ├── BridgeConfig.cs        # Configuration (port, secret, access mode)
│       ├── Com/                   # Outlook COM automation
│       │   ├── OutlookWrapper.cs  # All Outlook operations via COM
│       │   └── StaDispatcher.cs   # STA thread dispatcher for COM interop
│       └── Security/
│           └── BridgeSecurity.cs  # HMAC-SHA256 signing, replay protection
│
├── test/                          # All tests (vitest)
│   ├── node/                      # Unit tests (mirrors src/node/ structure)
│   │   ├── accounts/              # AccountManager tests
│   │   ├── auth/                  # Token cache tests
│   │   ├── db/                    # SQLite logger tests
│   │   ├── graph/                 # GraphClient, mail, calendar, contacts, delta
│   │   ├── output/                # Formatter, render, last-results
│   │   ├── security/              # Crypto, permissions, token-validator
│   │   ├── telemetry/             # Collector tests
│   │   └── watch/                 # Watcher, webhook, subscription, rules, fast-poll
│   ├── unit/
│   │   └── bridge/                # COM Bridge tests (108 tests)
│   │       ├── security.test.js   # HMAC, auth headers, access mode, send controls
│   │       ├── api-contract.test.js # JSON shape contracts for all operations
│   │       ├── mock-server.test.js  # Mock bridge HTTP server tests
│   │       └── provider-config.test.js # Provider config validation
│   ├── dotnet/
│   │   └── native-binary.test.js  # NativeAOT binary feature parity tests
│   ├── shared/
│   │   └── cli.test.js            # CLI integration tests (both runtimes)
│   ├── e2e/                       # Real API tests (OUTLOOK_CLI_E2E=1)
│   │   ├── helpers.js
│   │   ├── mail-lifecycle.test.js
│   │   ├── mail-send.test.js
│   │   └── soak/                  # Long-running real API tests
│   └── stress/                    # Scale, performance, integrity tests
│       ├── scale/
│       ├── performance/
│       ├── integrity/
│       └── soak/
│
├── docs/                          # Documentation
│   ├── self-hosting.md            # Complete setup guide (12 sections)
│   ├── AZURE-SETUP.md             # App Registration walkthrough
│   ├── MULTI-ACCOUNT.md           # Multi-account usage
│   ├── SECURITY.md                # Security model
│   ├── JSON-INPUT.md              # JSON input file format
│   ├── DELEGATE-ACCESS.md         # Delegate access and aliases
│   ├── WATCH-MODE.md              # Watch modes (poll/fast-poll/webhook)
│   ├── DIAGNOSTICS.md             # Operations log, telemetry, doctor command
│   ├── TESTING.md                 # Testing guide
│   └── DIRECTORY-STRUCTURE.md     # This file
│
├── skill/                         # AI agent integration
│   ├── openclaw/                  # OpenClaw platform
│   │   ├── SKILL.md               # Skill definition + command reference
│   │   ├── setup.ps1              # PowerShell setup script
│   │   ├── setup.sh               # Bash setup script
│   │   ├── gateway.ps1            # PowerShell gateway (email → JSONL)
│   │   └── gateway.sh             # Bash gateway (email → JSONL)
│   └── nanoclaw/                  # NanoClaw platform
│       ├── SKILL.md               # Skill definition + container config
│       ├── setup.sh               # Container setup script
│       └── gateway.sh             # Container gateway (email → JSONL)
│
├── publish/                       # NativeAOT binaries (git-ignored)
│   ├── win-x64/outlook-cli.exe
│   ├── win-arm64/outlook-cli.exe
│   ├── osx-arm64/outlook-cli
│   └── linux-x64/outlook-cli
│
├── scripts/                       # Helper scripts
│   ├── self-host-azure.ps1        # Azure App Registration automation
│   ├── self-host-client.ps1       # Client setup automation
│   └── scale-test.js              # Scale test runner
│
├── plan/                          # Design documents
├── config/                        # Configuration templates
├── build.ps1                      # Unified build/test/publish script
├── outlook-cli.sln                # Visual Studio solution file
├── package.json                   # Node.js dependencies and scripts
├── README.md                      # Getting started guide
├── LICENSE                        # License
└── .gitignore                     # Git ignore rules
```

## Module Dependency Graph

```
CLI Commands (src/node/cli/*.js)
    │
    ├── accounts/manager.js ──→ config.js, config-schema.js
    ├── contacts/aliases.js
    ├── input.js
    ├── output/render.js ──→ formatter.js, markdown.js, html.js
    │
    └── graph/client.js
            │
            ├── auth/msal-client.js ──→ auth/token-cache.js ──→ security/crypto.js
            ├── security/token-validator.js
            ├── security/permissions.js
            │
            ├── graph/mail.js, calendar.js, contacts.js, delta.js
            │
            └── watch/watcher.js ──→ watch/webhook-watcher.js
                                       ├── watch/webhook-server.js
                                       ├── watch/tunnel.js
                                       └── watch/subscription.js
```

## Shared File Formats

Both Node.js and C# implementations use identical file formats for interoperability:

| File | Location | Format |
|---|---|---|
| Account registry | `~/.outlook-cli/accounts.json` | JSON |
| Contact aliases | `~/.outlook-cli/aliases.json` | JSON |
| Token cache | `~/.outlook-cli/cache-{alias}.enc` | Binary (salt:32 + iv:12 + authTag:16 + ciphertext) |
| Delta tokens | `~/.outlook-cli/delta-{alias}.json` | JSON |
| Config | `~/.outlook-cli/config.json` | JSON (optional) |
| Operations log | `~/.outlook-cli/outlook-cli.db` | SQLite (WAL mode) |

## Running Tests

```bash
npm test                           # All tests (~750 tests, vitest)
npm run test:verbose               # Detailed output
npm run test:coverage              # Coverage report
npx vitest run test/node/graph/    # Single directory
npx vitest run -t "should handle"  # Pattern match

# After C# changes, republish and retest:
dotnet publish src/dotnet/OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64
npm test

# Cross-runtime CLI tests:
OUTLOOK_CLI_BIN="dotnet run --project src/dotnet" npm test
```
