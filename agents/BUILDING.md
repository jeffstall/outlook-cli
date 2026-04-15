# Building & Testing — outlook-cli

## Quick Reference

```bash
# ── Node.js ─────────────────────────────────────────────────────────────
npm install                              # Install dependencies (first time)
npm test                                 # Run all vitest tests (~750 tests)
npm run test:verbose                     # Same, with detailed output
npm run test:coverage                    # With coverage report

# Run specific tests
npx vitest run test/node/security/crypto.test.js   # Single file
npx vitest run -t "should encrypt"                 # By test name pattern
npx vitest run test/node/graph/                    # All tests in a directory

# ── C# (.NET 8) ─────────────────────────────────────────────────────────
dotnet build src\dotnet\OutlookCli.csproj                    # Build
dotnet run --project src\dotnet\OutlookCli.csproj -- --help  # Run from source

# ── NativeAOT Binary ────────────────────────────────────────────────────
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
publish\win-x64\outlook-cli.exe --version                    # Verify

# ── Unified Build Script ────────────────────────────────────────────────
.\build.ps1 all                          # Build + test both
.\build.ps1 all -Publish                 # Build + test + publish NativeAOT
.\build.ps1 node -TestOnly              # Just run Node.js tests
.\build.ps1 dotnet -Publish -Runtime all # Publish all 4 platforms
```

## What Gets Built

### Node.js

No build step. Node.js runs ESM modules directly from `src/node/`. The entry point is `bin/outlook-cli.js`, which imports `src/node/cli/index.js`.

### C# NativeAOT

The C# project compiles to a self-contained native binary via .NET 8 NativeAOT:

| Target | Binary | Size |
|---|---|---|
| `win-x64` | `publish/win-x64/outlook-cli.exe` | ~10 MB |
| `win-arm64` | `publish/win-arm64/outlook-cli.exe` | ~10 MB |
| `osx-arm64` | `publish/osx-arm64/outlook-cli` | ~10 MB |
| `linux-x64` | `publish/linux-x64/outlook-cli` | ~10 MB |

**Critical**: Always republish NativeAOT binaries after any C# code changes. The published binary is a standalone executable — it does not use `dotnet run`. If you change C# source and forget to republish, the binary test suite runs against stale code.

```powershell
# After ANY change to src/dotnet/**:
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
```

## Test Suites

### Test Directory Structure

```
test/
├── node/                    # Unit tests for Node.js modules
│   ├── accounts/            # AccountManager tests
│   ├── auth/                # Token cache tests
│   ├── db/                  # SQLite logger tests
│   ├── graph/               # GraphClient, mail, calendar, contacts, delta
│   ├── output/              # Formatter, render, last-results
│   ├── security/            # Crypto, permissions, token-validator
│   ├── telemetry/           # Collector tests
│   └── watch/               # Watcher, webhook, subscription, rules, fast-poll
├── dotnet/
│   └── native-binary.test.js  # NativeAOT binary feature parity tests
├── shared/
│   └── cli.test.js            # CLI integration tests (both runtimes)
├── e2e/                       # End-to-end tests (require real auth)
│   ├── helpers.js
│   ├── mail-lifecycle.test.js
│   ├── mail-send.test.js
│   └── soak/                  # Long-running real API tests
└── stress/                    # Scale, performance, integrity tests
    ├── scale/                 # Large data sets
    ├── performance/           # Memory, throughput
    ├── integrity/             # Data fidelity, SQLite
    └── soak/                  # Long-running stability
```

### What Tests Run by Default

`npm test` runs ALL test files in `test/` via vitest. This includes:
- ~700+ Node.js unit tests (fast, fully offline, mocked dependencies)
- NativeAOT binary tests (requires `publish/win-x64/outlook-cli.exe`)
- CLI integration tests
- Stress/scale tests (run against mocks, not real APIs)

E2E tests that hit real Microsoft Graph APIs are gated behind `OUTLOOK_CLI_E2E=1`.

### Test Categories and When to Run

| Category | Command | When |
|---|---|---|
| All tests | `npm test` | Before every commit |
| Node.js unit | `npx vitest run test/node/` | During Node.js development |
| C# binary | `npx vitest run test/dotnet/` | After C# changes + republish |
| CLI integration | `npx vitest run test/shared/` | After command interface changes |
| Single module | `npx vitest run test/node/graph/client.test.js` | While working on a specific module |
| By name | `npx vitest run -t "should handle 429"` | While debugging a specific behavior |
| E2E (real API) | `OUTLOOK_CLI_E2E=1 npm test` | Final validation with real account |

## NativeAOT Considerations

### SQLite Provider

NativeAOT requires explicit SQLite provider setup. The project uses:
- `SQLitePCLRaw.provider.e_sqlite3` (NOT `bundle_e_sqlite3`)
- `SQLitePCLRaw.lib.e_sqlite3`
- `SQLitePCLRaw.core`

Code must call `raw.SetProvider(new SQLite3Provider_e_sqlite3())` before any database access.

### JSON Serialization

NativeAOT forbids reflection-based JSON serialization. All types must be registered in `OutlookCliJsonContext.cs`:

```csharp
[JsonSerializable(typeof(MyNewType))]
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

If you add a new type that gets serialized/deserialized, register it in the context or NativeAOT will fail at runtime with a missing metadata exception.

### System.CommandLine

Pinned to `2.0.0-beta4`. Do not upgrade — the API changed significantly in later betas and the stable 2.x release.

## Verifying a Complete Change

After making changes to both implementations:

```powershell
# 1. Run all Node.js tests
npm test

# 2. Build C# implementation
dotnet build src\dotnet\OutlookCli.csproj

# 3. Publish NativeAOT binary
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64

# 4. Run all tests again (includes binary tests against fresh publish)
npm test

# 5. Verify both runtimes produce same output
node bin\outlook-cli.js --version
publish\win-x64\outlook-cli.exe --version

# Or use the unified script:
.\build.ps1 all -Publish
```
