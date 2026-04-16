# Test Coverage Matrix

This document maps every CLI command to its test coverage across unit tests (mocked) and integration tests (live Graph API).

## Quick Stats

| Category | Unit Tests | Integration Tests | Total |
|----------|-----------|-------------------|-------|
| Mail | ~120 | ~62 | ~182 |
| Calendar | ~30 | ~17 | ~47 |
| Contacts | ~15 | ~7 | ~22 |
| Auth | ~20 | ~2 | ~22 |
| Account | ~15 | ~2 | ~17 |
| Log | ~10 | ~2 | ~12 |
| Doctor | ~5 | ~2 | ~7 |
| Output | ~30 | ~6 | ~36 |
| Watch | ~40 | 0 | ~40 |
| Cross-cutting | ~20 | ~5 | ~25 |

## How to Run

```bash
# Unit tests only (fast, no network, no auth)
npm test

# Integration tests only (requires OUTLOOK_CLI_E2E=1 and authenticated account)
npm run test:integration

# Everything
npm run test:all

# With C# binary instead of Node.js
OUTLOOK_CLI_BIN="publish/win-x64/outlook-cli.exe" npm run test:integration
```

## Mail Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `mail inbox` | `--top`, `--unread`, `--folder` | `test/unit/graph/mail.test.js` | `test/integration/mail-read.test.js` | Read-only |
| `mail read <id>` | `--plain` | `test/unit/graph/mail.test.js` | `test/integration/mail-read.test.js` | Read-only |
| `mail search <query>` | `--top` | `test/unit/graph/mail.test.js` | `test/integration/mail-read.test.js` | Read-only |
| `mail folders` | — | `test/unit/graph/mail.test.js` | `test/integration/mail-read.test.js` | Read-only |
| `mail draft` | `--to`, `--cc`, `--bcc`, `--subject`, `--body`, `--body-file`, `--body-content-type`, `--importance`, `--input` | `test/unit/graph/mail.test.js` | `test/integration/mail-draft-options.test.js`, `test/integration/mail-lifecycle.test.js` | Creates draft |
| `mail reply <id>` | `--body`, `--all` | `test/unit/graph/mail.test.js` | `test/integration/mail-reply-forward.test.js` | Creates reply draft |
| `mail forward <id>` | `--to`, `--comment` | `test/unit/graph/mail.test.js` | `test/integration/mail-reply-forward.test.js` | Creates forward draft |
| `mail send <id>` | `--yes` | `test/unit/graph/mail.test.js` | `test/integration/mail-lifecycle.test.js`, `test/integration/mail-send.test.js` | **IRREVERSIBLE** |
| `mail move <id>` | `--folder` | `test/unit/graph/mail.test.js` | `test/integration/mail-move-delete.test.js`, `test/integration/mail-lifecycle.test.js` | Moves to folder |
| `mail flag <id>` | `--unflag` | `test/unit/graph/mail.test.js` | `test/integration/mail-lifecycle.test.js` | Toggles flag |
| `mail mark-read <id>` | `--unread` | `test/unit/graph/mail.test.js` | `test/integration/mail-lifecycle.test.js` | Toggles read |
| `mail delete <id>` | `--yes` | — | `test/integration/mail-move-delete.test.js`, `test/integration/mail-lifecycle.test.js` | Soft-delete |

## Calendar Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `calendar today` | `--timezone` | `test/unit/graph/calendar.test.js` | `test/integration/calendar-read.test.js`, `test/integration/calendar-lifecycle.test.js` | Read-only |
| `calendar week` | `--timezone` | `test/unit/graph/calendar.test.js` | `test/integration/calendar-read.test.js` | Read-only |
| `calendar range` | `--start`, `--end`, `--timezone` | `test/unit/graph/calendar.test.js` | `test/integration/calendar-read.test.js` | Read-only |
| `calendar view <id>` | — | `test/unit/graph/calendar.test.js` | `test/integration/calendar-lifecycle.test.js`, `test/integration/calendar-read.test.js` | Read-only |
| `calendar list-calendars` | — | `test/unit/graph/calendar.test.js` | `test/integration/calendar-read.test.js` | Read-only |
| `calendar create` | `--subject`, `--start`, `--end`, `--timezone`, `--body`, `--location`, `--attendees` | `test/unit/graph/calendar.test.js` | `test/integration/calendar-lifecycle.test.js` | Creates event |
| `calendar delete <id>` | `--yes` | — | `test/integration/calendar-lifecycle.test.js` | Deletes event |

## Contacts Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `contacts search <query>` | `--top` | `test/unit/graph/contacts.test.js` | `test/integration/contacts.test.js` | Read-only, Graph API |
| `contacts alias set <name> <email>` | — | `test/unit/contacts/aliases.test.js` | `test/integration/contacts.test.js` | Local-only |
| `contacts alias remove <name>` | — | `test/unit/contacts/aliases.test.js` | `test/integration/contacts.test.js` | Local-only |
| `contacts alias list` | — | `test/unit/contacts/aliases.test.js` | `test/integration/contacts.test.js` | Local-only |

## Auth Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `auth login` | `--device-code`, `--tenant`, `--client-id` | `test/unit/auth/token-cache.test.js` | — | Requires interactive browser |
| `auth logout` | — | `test/unit/auth/token-cache.test.js` | — | Clears cached tokens |
| `auth status` | — | `test/unit/auth/token-cache.test.js` | `test/integration/account-local.test.js` | Read-only |

## Account Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `account add <alias>` | `--client-id`, `--tenant` | `test/unit/accounts/account-manager.test.js` | — | Local-only |
| `account remove <alias>` | — | `test/unit/accounts/account-manager.test.js` | — | Local-only |
| `account list` | — | `test/unit/accounts/account-manager.test.js` | `test/integration/account-local.test.js` | Local-only |
| `account set-default <alias>` | — | `test/unit/accounts/account-manager.test.js` | — | Local-only |

## Log Commands

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `log search` | `-a`, `-o`, `-s`, `--status`, `--correlation-id`, `-n` | `test/unit/db/log-commands.test.js` | `test/integration/account-local.test.js` | Local SQLite |
| `log summary` | `-d` | `test/unit/db/log-commands.test.js` | `test/integration/account-local.test.js` | Local SQLite |

## Doctor & Upgrade

| Command | Options | Unit Test | Integration Test | Notes |
|---------|---------|-----------|-----------------|-------|
| `doctor` | `--offline` | — | `test/integration/account-local.test.js` | Health check |
| `upgrade` | — | `test/unit/upgrade.test.js` | — | Version migration |

## Cross-Cutting Features

| Feature | Unit Test | Integration Test | Notes |
|---------|-----------|-----------------|-------|
| Short ID resolution (`1`, `2`, `3`) | `test/unit/output/last-results.test.js` | `test/integration/short-ids.test.js` | Ephemeral, single-caller |
| `--format json` | `test/unit/output/render.test.js` | `test/integration/output-formats.test.js` | All commands |
| `--format markdown` | `test/unit/output/render.test.js` | `test/integration/output-formats.test.js` | All commands |
| `--format html` | `test/unit/output/render.test.js` | `test/integration/output-formats.test.js` | All commands |
| `--output <file>` | `test/unit/output/render.test.js` | `test/integration/output-formats.test.js` | Write to file |
| `--as <email>` (delegate) | — | — | Requires delegate setup |
| `--input <file>` (JSON merge) | `test/unit/input.test.js` | `test/integration/mail-draft-options.test.js` | CLI flags override JSON |
| `"me"` keyword in recipients | — | `test/integration/mail-lifecycle.test.js`, `test/integration/mail-send.test.js` | Resolves to account email |
| Error messages (no stack traces) | `test/unit/errors.test.js` | `test/integration/error-messages.test.js` | User-friendly output |
| NativeAOT binary | `test/unit/dotnet/native-binary.test.js` | — | Command parsing, help text |

## Test Directory Structure

```
test/
├── unit/                    # Unit tests (mocked, fast, no network)
│   ├── accounts/            # AccountManager tests
│   ├── auth/                # Token cache, MSAL tests
│   ├── contacts/            # Alias resolution tests
│   ├── db/                  # SQLite logger, log command tests
│   ├── dotnet/              # NativeAOT binary smoke tests
│   ├── graph/               # Graph API wrapper tests (mocked HTTP)
│   ├── output/              # Formatter, renderer, last-results tests
│   ├── scale/               # Large inbox, error recovery tests
│   ├── security/            # Crypto, permissions, token validator tests
│   ├── telemetry/           # Telemetry collector tests
│   ├── watch/               # Watcher, webhook, subscription tests
│   ├── config-schema.test.js
│   ├── errors.test.js
│   ├── input.test.js
│   ├── upgrade.test.js
│   └── version.test.js
├── integration/             # Integration tests (live Graph API)
│   ├── helpers.js           # Test utilities (runCli, throttle, pollUntil)
│   ├── account-local.test.js
│   ├── calendar-lifecycle.test.js
│   ├── calendar-read.test.js
│   ├── contacts.test.js
│   ├── error-messages.test.js
│   ├── mail-draft-options.test.js
│   ├── mail-errors.test.js
│   ├── mail-lifecycle.test.js
│   ├── mail-move-delete.test.js
│   ├── mail-read.test.js
│   ├── mail-reply-forward.test.js
│   ├── mail-send.test.js
│   ├── output-formats.test.js
│   ├── short-ids.test.js
│   ├── soak/                # Long-running soak tests
│   └── throttle-runner.js
├── shared/                  # Cross-implementation CLI tests
│   └── cli.test.js
└── stress/                  # Scale, performance, and soak tests
    ├── fixtures/
    ├── integrity/
    ├── performance/
    ├── scale/
    └── soak/
```

## Diagnosing Test Failures

### Unit test failure
Unit tests use mocks — failures indicate a code logic bug, not an API issue.
```bash
npx vitest run test/unit/graph/mail.test.js --reporter=verbose
```

### Integration test failure
Integration tests hit live APIs — failures may be transient (rate limits, network).
```bash
# Run a single integration test file
OUTLOOK_CLI_E2E=1 npx vitest run test/integration/mail-read.test.js --reporter=verbose

# Check if it's a rate limit issue (429 in stderr)
OUTLOOK_CLI_E2E=1 npx vitest run test/integration/mail-read.test.js 2>&1 | grep -i "429\|throttle\|rate"
```

### C# binary test failure
If unit tests pass but the NativeAOT binary fails, it's likely a missing `JsonContext` type or serialization issue.
```bash
# Rebuild and retest
dotnet publish src/dotnet -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64
npx vitest run test/unit/dotnet/native-binary.test.js --reporter=verbose
```

### CI pipeline test categories
```bash
# Fast CI (< 30 seconds): unit tests only
npm test

# Full CI (3-5 minutes): unit + integration
npm run test:all

# Nightly: include soak tests
OUTLOOK_CLI_E2E=1 npx vitest run test/integration/soak/ --pool=forks --poolOptions.forks.singleFork
```
