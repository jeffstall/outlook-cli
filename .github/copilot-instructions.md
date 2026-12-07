# Copilot Instructions — outlook-cli

> **For comprehensive agent documentation**, see the `agents/` directory:
> `agents/ARCHITECTURE.md`, `agents/BUILDING.md`, `agents/MAKING-CHANGES.md`,
> `agents/TESTING.md`, `agents/REAL-WORLD-VALIDATION.md`, `agents/COMMON-PITFALLS.md`

## Build, Test, Lint

```bash
npm install                              # Install dependencies
npm test                                 # Run all tests (vitest)
npm run test:verbose                     # Detailed test output
npx vitest run test/node/security/crypto.test.js  # Run a single test file
npx vitest run -t "should encrypt"       # Run tests matching a name
npm run test:watch                       # Watch mode (re-runs on save)
npm run test:coverage                    # Coverage report
```

The C# implementation builds separately:

```bash
dotnet build src/dotnet                  # Build C# implementation
```

CLI integration tests can run against either implementation:

```bash
OUTLOOK_CLI_BIN="dotnet run --project src/dotnet" npm test
```

Linting (ESLint):

```bash
npm run lint                             # Check for lint errors
npm run lint:fix                         # Auto-fix lint errors
```

No build step is needed for Node.js — it runs directly as ES modules.

## Quality Non-Negotiables

<!-- WHY: These 12 rules prevent recurring issues found in past reviews.
     They act as a pre-commit checklist — every change must satisfy all applicable rules. -->

Every change must satisfy all applicable rules. Link targets have full details.

1. **Add WHY comments** on every non-trivial block — explain *intent*, not behavior. Future maintainers need to know *why* a choice was made, not what the code does. (→ `agents/MAKING-CHANGES.md` §WHY Comments)
2. **Never expose .NET stack traces** to users — catch all exceptions, show actionable messages with error codes, offer `--verbose` for diagnostics. Stack traces leak internals and confuse non-developers. (→ `agents/COMMON-PITFALLS.md` §47)
3. **Both runtimes stay in sync** — every behavioral change in Node.js must be mirrored in C# and vice versa. Divergence causes silent data-format or UX inconsistencies. (→ `agents/MAKING-CHANGES.md` §Dual-Implementation Rule)
4. **Never break existing tests** — run the full test suite before AND after changes. If tests fail, fix them before proceeding. No exceptions.
5. **Always republish binaries** — after ANY C# or bridge change, republish NativeAOT and bridge binaries, then verify. Forgetting this is the #1 cause of "works on my machine" bugs. (→ `agents/COMMON-PITFALLS.md` §1)
6. **Zero compiler warnings** — C# builds must be warning-free; `npm run lint` must pass with 0 errors. Warnings are tomorrow's bugs.
7. **Security review** — check forbidden scopes, atomic I/O, no secrets in logs, token validation on every request. This tool handles enterprise credentials. (→ `agents/MAKING-CHANGES.md` §Security Constraints)
8. **Test commenting standard** — every test must explain what it verifies, why that matters, and how to debug failures. Uncommented tests become unmaintainable.
9. **100-column comment width** — all comments must extend to ~95-100 columns before wrapping. Do NOT wrap at 70-80 columns. (→ `agents/MAKING-CHANGES.md` §Comment Formatting Standard)
10. **Blank line before comments** — when a comment follows a line of code, always insert a blank line between the code and the comment. "code/comment/code" is wrong; "code/blank-line/comment/code" is correct. (→ `agents/MAKING-CHANGES.md` §Blank Line Before Comments)
11. **Documentation update** — if user-facing behavior changes, update `docs/usage/` in the same commit. Docs that lag behind code are worse than no docs. (→ `agents/MAKING-CHANGES.md` §Documentation Update Rule)
12. **Test dashboard** — run `node scripts/test-report.js` after changes, report pass/fail/skip metrics. Quantify test health, don't guess.
13. **Real-world validation** for auth/crypto/network changes — mocks systematically miss real bugs (token expiry, TLS errors, COM threading). (→ `agents/REAL-WORLD-VALIDATION.md`)
14. **Actionable error messages** — every error must tell the user what happened AND what to do about it. "Access denied" is not actionable; "Access denied — run `outlook-cli auth login --account work`" is.

## Architecture

This is a CLI for Microsoft Outlook (email + calendar) via the Microsoft Graph API. It has two implementations — a **Node.js reference implementation** (`src/node/`) and a **C# optimized implementation** (`src/dotnet/`) — that share the same command structure, file formats, and CLI integration test suite.

### Request flow

```
bin/outlook-cli.js → src/node/cli/index.js (Commander.js program)
  → src/node/cli/{mail,calendar,contacts,auth,account,watch}.js (command handlers)
    → src/node/graph/client.js (GraphClient: auth, retry, rate-limit, pagination)
      → src/node/auth/msal-client.js → src/node/auth/token-cache.js → src/node/security/crypto.js
      → src/node/security/token-validator.js (defense-in-depth scope check on EVERY request)
      → src/node/graph/{mail,calendar,contacts,delta}.js (Graph API endpoints)
    → src/node/output/render.js → src/node/output/{formatter,markdown,html}.js
```

### Output dispatch (Strategy pattern)

`render.js` dispatches to format-specific modules (`formatter.js`, `markdown.js`, `html.js`). Each module exports functions named after entity types (`mailList`, `mailDetail`, `eventList`, etc.). The `output()` helper resolves the format, renders, and writes to stdout or file.

### Delegate access

`GraphClient.userPath` returns `/me` for own account or `/users/{email}` for delegate access (`--as` flag). All Graph API modules prepend `userPath` to their endpoint paths.

### Watch mode

Uses Microsoft Graph delta queries (not webhooks). Single-account mode stores delta tokens in `~/.outlook-cli/delta-{alias}.json`. Multi-job mode (`--config watches.json`) runs multiple watches with independent schedules, rule-based condition matching, and action execution (move, mark-read, flag, run commands, channel delivery).

### Configurable permissions

Accounts.json supports a `defaults` block inherited by all accounts, `parent` chains for hierarchical config, and `+`/`-` modifiers on allowed/forbidden scope lists. `send_to` whitelists restrict recipients per-account.

### Operation logging (SQLite)

`src/node/db/database.js` manages `~/.outlook-cli/outlook-cli.db` (WAL mode). `src/node/db/logger.js` provides correlation-ID-based operation logging (start/complete/fail).

### Telemetry

`src/node/telemetry/collector.js` provides an in-memory ring buffer (1000 events), optional SQLite persistence, and process snapshots. Disabled by default; enable via `OUTLOOK_CLI_TELEMETRY=1`.

### Node.js ↔ C# interoperability

Both implementations use identical file formats in `~/.outlook-cli/`:
- `cache-{alias}.enc` — AES-256-GCM encrypted MSAL token cache (binary: salt(32) + iv(16) + authTag(16) + ciphertext)
- `accounts.json`, `aliases.json`, `config.json`, `delta-{alias}.json`

The encryption uses PBKDF2-SHA512 with 310,000 iterations. A cache encrypted by Node.js decrypts in C# and vice versa.

### Bridge Architecture

<!-- WHY: COM Bridge exists because some enterprise environments block Graph API
     at the network level. This section orients agents before they touch bridge code. -->

- **COM Bridge** for enterprise environments where Graph API is blocked by network policy
- HMAC-SHA256 authentication, AES-256-GCM payload encryption, read-only mode
- Provider abstraction: same CLI commands work transparently with Graph API or COM Bridge
- Bridge requires Outlook Desktop (classic) running in an interactive user session (not Session 0)
- See `agents/ARCHITECTURE.md` §Request Flow — COM Bridge for details

## Key Conventions

### Security — CRITICAL

- **Graph/MSAL rejects `Mail.ReadWrite.All`** — keep both existing Graph token validators unchanged. `Mail.Send` and `Mail.Send.Shared` remain allowed subject to account policy.
- **Optional native Outlook is a separate Exchange delegated-read context** — see `docs/usage/native-outlook.md` (§Native token and operation policy). Never export its WAM token, pass it to Graph, infer Graph permission semantics from scope spelling, or enable unsupported writes by changing account mode. Keep Windows/OWA code in the separately installed module.
- `validateTokenScopes()` in `src/node/security/token-validator.js` runs on **every token acquisition** as defense-in-depth. It checks both the MSAL result's scopes array and the decoded JWT `scp` claim.
- Personal Microsoft accounts return opaque (non-JWT) tokens. Token validators must handle this gracefully (return valid, validate via MSAL scopes array instead).

### Module patterns

- **ESM only** (`"type": "module"`). All imports must use `.js` extensions.
- **Named exports only** — no default exports. Use `export function` or `export { name }`.
- **Factory functions** for stateful objects: `createGraphClient()`, `createMsalClient()`, `createCachePlugin()`.
- **Singleton with reset**: `AccountManager` uses `getAccountManager()` / `resetAccountManager()` (reset is for test isolation).

### Error handling

- Throw immediately for validation errors with actionable context (e.g., "Run `outlook-cli auth login` to authenticate").
- Network retry: 401 → clear token cache + retry; 429 → wait `Retry-After` seconds + retry; other errors → throw.
- Decryption failures degrade gracefully (log warning, start with empty cache, user re-authenticates).

### Config resolution (last wins)

1. Hardcoded defaults → 2. Environment variables → 3. `~/.outlook-cli/config.json` → 4. Per-account settings in `accounts.json` → 5. CLI flags.

Config file intentionally overrides env vars (see `Object.assign` in `src/node/config.js`).

### Testing conventions

- **Vitest** with Jest-compatible API (`describe`/`it`/`expect`/`vi.mock()`).
- Test files organized by category: `test/node/<module>/`, `test/dotnet/`, `test/shared/`, `test/stress/`.
- Stress tiers: `test/stress/scale/` (@stress), `test/stress/integrity/` (@stress), `test/stress/performance/` (@perf), `test/stress/soak/` (@soak).
- Tests are fully offline — no network calls, no real Microsoft auth. Mock external dependencies with `vi.mock()`.
- Crypto tests use **real encryption** (not mocks) — expect ~300ms overhead per test.
- Tests that write to disk create unique temp directories and clean up in `afterEach`.
- Test names use `should <expected behavior>` format.

### Input merging

Commands support `--input <file>` for JSON parameter files. **CLI flags always override JSON values.** `bodyFile` takes priority over inline `body`. HTML content type is auto-detected from `.html`/`.htm` file extensions.

## Target Audience

> This tool is deployed and reviewed by Windows OS system engineers and Outlook/Exchange security experts. Documentation must be precise, security must be enterprise-grade, and errors must be actionable. Every commit is reviewed with this audience in mind.
