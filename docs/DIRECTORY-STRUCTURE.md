# Project Directory Structure

This document describes the complete directory layout for both the Node.js reference implementation and the C# optimized implementation.

## Top-Level Layout

```
outlook-cli/
├── bin/                        # CLI entry points
│   └── outlook-cli.js          # Node.js entry point (#!/usr/bin/env node)
│
├── src/                        # Node.js source (reference implementation)
│   ├── cli/                    # CLI command definitions (Commander.js)
│   │   ├── index.js            # Program setup, global options, command registration
│   │   ├── auth.js             # auth login/logout/status commands
│   │   ├── account.js          # account add/remove/list/set-default commands
│   │   ├── mail.js             # mail inbox/read/search/draft/reply/forward/... commands
│   │   ├── calendar.js         # calendar today/week/range/view/create commands
│   │   ├── contacts.js         # contacts search, alias set/remove/list commands
│   │   └── watch.js            # watch command (real-time delta sync)
│   │
│   ├── auth/                   # Authentication layer
│   │   ├── msal-client.js      # MSAL PublicClientApplication factory, scopes, silent token
│   │   ├── auth-flows.js       # Interactive (PKCE) and device code login flows
│   │   └── token-cache.js      # Encrypted MSAL token cache plugin (ICachePlugin)
│   │
│   ├── graph/                  # Microsoft Graph API wrappers
│   │   ├── client.js           # HTTP client: auth, retry, rate-limit, delegate access
│   │   ├── mail.js             # Mail endpoints (inbox, read, search, draft, send, ...)
│   │   ├── calendar.js         # Calendar endpoints (calendarView, events, create)
│   │   ├── contacts.js         # Contacts search (personal + People API)
│   │   └── delta.js            # Delta query engine for watch mode
│   │
│   ├── watch/                  # Watch/event system
│   │   └── watcher.js          # Orchestrator: poll loop, event emission, JSONL output
│   │
│   ├── accounts/               # Multi-account management
│   │   └── manager.js          # Account registry (add/remove/list/default)
│   │
│   ├── contacts/               # Contact aliases
│   │   └── aliases.js          # Alias CRUD + resolution (name → email)
│   │
│   ├── security/               # Defense-in-depth security
│   │   ├── crypto.js           # AES-256-GCM encrypt/decrypt (token cache encryption)
│   │   └── token-validator.js  # Scope validation (reject Mail.Send tokens)
│   │
│   ├── output/                 # Output formatting
│   │   ├── formatter.js        # Text table formatter
│   │   ├── render.js           # Format dispatcher (text/json/markdown/html)
│   │   ├── markdown.js         # Markdown table formatter
│   │   └── html.js             # HTML formatter
│   │
│   ├── config.js               # Config loading (env vars → config file → defaults)
│   └── input.js                # JSON input file loading + merge logic
│
├── test/                       # Tests (Node.js — also runs CLI integration tests)
│   ├── *.test.js               # Unit tests (crypto, token, formatter, delta, watcher, ...)
│   └── cli-integration/        # CLI integration tests (cross-implementation)
│       └── cli.test.js         # Tests that spawn the CLI binary and check output
│                               # Set OUTLOOK_CLI_BIN to test C# implementation
│
├── csharp/                     # C# optimized implementation
│   └── OutlookCli/
│       ├── OutlookCli.csproj   # .NET 8 project file
│       ├── Program.cs          # Entry point + System.CommandLine setup
│       ├── Auth/               # Authentication (mirrors src/auth/)
│       ├── Graph/              # Graph API (mirrors src/graph/)
│       ├── Security/           # Crypto + token validation (mirrors src/security/)
│       ├── Accounts/           # Account manager (mirrors src/accounts/)
│       ├── Contacts/           # Aliases (mirrors src/contacts/)
│       ├── Output/             # Output formatting (mirrors src/output/)
│       └── Cli/                # CLI commands (mirrors src/cli/)
│
├── docs/                       # Documentation
│   ├── AZURE-SETUP.md          # Step-by-step App Registration guide
│   ├── MULTI-ACCOUNT.md        # Multi-account usage
│   ├── SECURITY.md             # Security model
│   ├── JSON-INPUT.md           # JSON input file format
│   ├── DELEGATE-ACCESS.md      # Delegate access and aliases
│   ├── WATCH-MODE.md           # Watch/events real-time monitoring
│   └── TESTING.md              # Testing guide (how to run/diagnose/write tests)
│
├── skill/                      # AI agent integration
│   ├── SKILL.md                # OpenClaw skill definition
│   └── NANOCLAW.md             # NanoClaw container integration guide
│
├── plan/                       # Design documents
│   └── openclaw-outlook-plan.md
│
├── config/                     # Configuration templates
├── package.json                # Node.js dependencies and scripts
├── README.md                   # Getting started guide
├── LICENSE                     # License
└── .gitignore                  # Git ignore rules
```

## Module Dependency Graph

```
CLI Commands (cli/*.js)
    │
    ├── accounts/manager.js ──→ config.js
    ├── contacts/aliases.js
    ├── input.js
    ├── output/render.js ──→ formatter.js, markdown.js, html.js
    │
    └── graph/client.js
            │
            ├── auth/msal-client.js ──→ auth/token-cache.js ──→ security/crypto.js
            ├── security/token-validator.js
            │
            └── graph/mail.js, calendar.js, contacts.js, delta.js
```

## Shared File Formats

Both Node.js and C# implementations use identical file formats for interoperability:

| File | Location | Format |
|---|---|---|
| Account registry | `~/.outlook-cli/accounts.json` | JSON |
| Contact aliases | `~/.outlook-cli/aliases.json` | JSON |
| Token cache | `~/.outlook-cli/cache-{alias}.enc` | Binary (salt + iv + authTag + ciphertext) |
| Delta tokens | `~/.outlook-cli/delta-{alias}.json` | JSON |
| Config | `~/.outlook-cli/config.json` | JSON (optional) |

## Testing Architecture

```
test/
├── Unit Tests (*.test.js)          ← Test internal modules directly
│   ├── crypto.test.js              ← AES-256-GCM encrypt/decrypt
│   ├── token-validator.test.js     ← Scope validation
│   ├── account-manager.test.js     ← Account CRUD
│   ├── aliases.test.js             ← Alias resolution
│   ├── delta.test.js               ← Delta query engine
│   ├── watcher.test.js             ← Watch orchestrator
│   ├── formatter.test.js           ← Text output
│   ├── formatter-detailed.test.js  ← Detailed format tests
│   ├── render.test.js              ← Multi-format dispatch
│   ├── input.test.js               ← JSON input loading
│   └── token-cache.test.js         ← Encrypted cache persistence
│
└── CLI Integration Tests           ← Test the CLI binary externally
    └── cli-integration/
        └── cli.test.js             ← Spawns process, checks stdout/stderr/exit codes
                                       Works with BOTH Node.js and C# implementations
                                       Set OUTLOOK_CLI_BIN env var to switch

Running tests:
  npm test                           ← All tests (unit + CLI integration)
  npm run test:verbose               ← With detailed output
  npm run test:coverage              ← With coverage report
  OUTLOOK_CLI_BIN="dotnet run --project csharp/OutlookCli" npm test
                                     ← Run CLI tests against C# implementation
```
