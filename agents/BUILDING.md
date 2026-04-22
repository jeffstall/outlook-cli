# Building & Testing — outlook-cli

## Quick Reference

```bash
# ── Node.js ─────────────────────────────────────────────────────────────
npm install                              # Install dependencies (first time)
npm test                                 # Run all vitest tests (~750 tests)
npm run test:verbose                     # Same, with detailed output
npm run test:coverage                    # With coverage report

# IMPORTANT: Vitest 4.x — uses fileParallelism: false (not poolOptions.forks.singleFork)
# Sequential execution is required because tests share state files. See TESTING.md.

# Run specific tests
npx vitest run test/node/security/crypto.test.js   # Single file
npx vitest run -t "should encrypt"                 # By test name pattern
npx vitest run test/node/graph/                    # All tests in a directory

# ── C# (.NET 8+) ────────────────────────────────────────────────────────
dotnet build src\dotnet\OutlookCli.csproj                    # Build CLI
dotnet build src\bridge\Microsoft.M365Tool.Bridge.csproj     # Build COM Bridge
dotnet run --project src\dotnet\OutlookCli.csproj -- --help  # Run from source

# ── NativeAOT Binary ────────────────────────────────────────────────────
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
publish\win-x64\outlook-cli.exe --version                    # Verify

# ── COM Bridge (Windows-only, NOT NativeAOT) ───────────────────────────
dotnet publish src\bridge -c Release -o publish-bridge       # Build bridge server

# ── Unified Build Script ────────────────────────────────────────────────
.\build.ps1 all                          # Build + test both
.\build.ps1 all -Publish                 # Build + test + publish NativeAOT
.\build.ps1 node -TestOnly              # Just run Node.js tests
.\build.ps1 dotnet -Publish -Runtime all # Publish all 4 platforms
```

## Expected Output and Timing

This section describes what success looks like for each build command so you can quickly identify if something went wrong.

### `npm install`

**Typical time**: ~10–15 seconds (faster with warm cache via `--prefer-offline`).

```
added 47 packages, and audited 48 packages in 12s
```

If you see `npm warn` about peer dependencies, those are generally safe to ignore. A non-zero exit code or `npm ERR!` lines indicate a real failure.

### `npm test`

**Typical time**: ~26 seconds for all ~750 tests across all suites.

Vitest runs all test files under `test/` in parallel. Successful output ends with a summary block like this:

```
 ✓ test/node/security/crypto.test.js (18 tests) 312ms
 ✓ test/node/graph/client.test.js (45 tests) 198ms
 ✓ test/node/graph/mail.test.js (67 tests) 156ms
 ✓ test/dotnet/native-binary.test.js (42 tests) 1204ms
 ✓ test/shared/cli.test.js (38 tests) 890ms
   ... (many more suites)

 Test Files  28 passed (28)
      Tests  753 passed (753)
   Start at  10:15:32
   Duration  25.84s (transform 312ms, setup 45ms, collect 1.2s, tests 22.1s, environment 0ms, prepare 890ms)
```

Key things to check:
- **"0 failed"** — any failed test means something is broken
- **All test files listed** — if a file is missing, vitest may have crashed during collection
- **NativeAOT binary tests** (`test/dotnet/native-binary.test.js`) — these require the published binary to exist in `publish\win-x64\`; if the binary is missing, these tests fail with `ENOENT`

### `dotnet build src\dotnet`

**Typical time**: ~5 seconds (incremental), ~15 seconds (clean build).

```
  OutlookCli -> O:\Sources\GitHub\jeffstall\outlook-cli\src\dotnet\bin\Release\net8.0\OutlookCli.dll

Build succeeded.
    0 Warning(s)
    0 Error(s)
```

Any trim or AOT analysis warnings during build should be investigated — the project treats these seriously because they indicate potential NativeAOT runtime failures.

### `dotnet publish` (NativeAOT)

**Typical time**: ~30 seconds. The ILC (IL Compiler) phase takes the longest (~20 seconds) as it performs whole-program analysis and native code generation.

```
  OutlookCli -> O:\Sources\GitHub\jeffstall\outlook-cli\src\dotnet\bin\Release\net8.0\win-x64\publish\
  Generating native code
  OutlookCli -> O:\Sources\GitHub\jeffstall\outlook-cli\publish\win-x64\outlook-cli.exe
```

**Final binary size**: ~10 MB. This is a fully self-contained executable with no .NET runtime dependency. If the binary is significantly larger (>15 MB) or smaller (<5 MB), something has likely changed in the dependency tree.

The ILC phase output looks like:

```
  Compiling dependency graph
  Generating code for 2,847 methods
  Emitting R2R methods
  Generating native code
```

If ILC fails, it usually means a NativeAOT-incompatible pattern was introduced (reflection, dynamic code generation, etc.).

### `.\build.ps1 all`

Runs the full build and test pipeline for both implementations. Steps executed in order:

1. **Node.js: Install dependencies** — runs `npm install --prefer-offline --no-audit`
2. **Node.js: Run tests** — runs `npx vitest run` (all ~750 tests)
3. **.NET: Build (Release)** — runs `dotnet build` in Release configuration
4. **.NET: Run tests** — runs `dotnet test` if a .NET test project exists

**Typical time**: ~45 seconds total. Ends with a summary table:

```
═══════════════════════════════════════════════════
  Build Summary
═══════════════════════════════════════════════════
  [PASS] Node.js install
  [PASS] Node.js tests
  [PASS] .NET build
  [PASS] .NET tests

  ✅ All steps passed
```

### `.\build.ps1 all -Publish`

Same as above, plus NativeAOT publishing. Steps executed in order:

1. **Node.js: Install dependencies**
2. **Node.js: Run tests**
3. **.NET: Build (Release)**
4. **.NET: Run tests**
5. **.NET: Publish NativeAOT** — runs `dotnet publish` with NativeAOT for the current platform (or all platforms with `-Runtime all`)

**Typical time**: ~60–90 seconds total (the NativeAOT publish step adds ~30s per target platform).

The summary table includes binary sizes:

```
═══════════════════════════════════════════════════
  Build Summary
═══════════════════════════════════════════════════
  [PASS] Node.js install
  [PASS] Node.js tests
  [PASS] .NET build
  [PASS] .NET tests
  [PASS] Publish win-x64 — 10.2 MB

  ✅ All steps passed
```

With `-Runtime all`, you'll see four publish lines (one per platform).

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

NativeAOT compiles C# code ahead-of-time to a native executable. This eliminates the .NET runtime dependency but imposes several constraints that regularly catch developers off guard.

### SQLite Provider

NativeAOT requires explicit SQLite provider setup because the automatic provider discovery that works in normal .NET relies on reflection, which is stripped by the AOT compiler. The project uses:
- `SQLitePCLRaw.provider.e_sqlite3` (NOT `bundle_e_sqlite3` — the bundle uses reflection internally)
- `SQLitePCLRaw.lib.e_sqlite3` (the native SQLite library)
- `SQLitePCLRaw.core`

Code must call `raw.SetProvider(new SQLite3Provider_e_sqlite3())` before any database access (see `OperationsDb.InitProvider()`). Without this call, you'll get a runtime exception: "You need to call SQLitePCL.raw.SetProvider()."

### JSON Serialization

NativeAOT forbids reflection-based JSON serialization (`JsonSerializerIsReflectionEnabledByDefault=false` in `.csproj`). All types must be registered in `OutlookCliJsonContext.cs`:

```csharp
[JsonSerializable(typeof(MyNewType))]
[JsonSerializable(typeof(List<MyNewType>))]  // Don't forget collection types!
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

**Common mistake**: Forgetting to register a type. The code compiles fine, `dotnet run` works fine (it uses reflection as fallback), but the published NativeAOT binary crashes at runtime with `InvalidOperationException: Metadata for type 'MyNewType' was not provided by JsonSerializerContext`. Always test with the published binary, not `dotnet run`.

### NativeAOT Troubleshooting Quick Reference

| Symptom | Cause | Fix |
|---|---|---|
| `Missing metadata for type X` | Type not in JsonContext | Add `[JsonSerializable(typeof(X))]` to `OutlookCliJsonContext.cs` |
| `You need to call SetProvider()` | SQLite provider not initialized | Ensure `raw.SetProvider()` runs before any DB access |
| Trim warnings during publish | Assembly uses reflection | Add `<TrimmerRootAssembly>` in `.csproj` |
| Binary works on dev machine, crashes elsewhere | Missing native libs | Ensure `win-x64` matches target; check VC++ runtime |
| `dotnet run` works but binary doesn't | Reflection-dependent code | NativeAOT strips reflection — use source generators |

## NativeAOT Troubleshooting — Detailed

This section expands on the quick reference table above with full symptoms, root causes, and step-by-step fixes for common NativeAOT issues in outlook-cli.

### "Missing metadata" runtime error

**Symptom**:
```
System.InvalidOperationException: Metadata for type 'OutlookCli.Models.CalendarEventResponse' was not found
   in the source-generated JsonSerializerContext. Ensure that the type is registered via
   [JsonSerializable(typeof(CalendarEventResponse))] on OutlookCliJsonContext.
```

This crash happens **only in the published NativeAOT binary** — `dotnet run` works fine because it falls back to reflection-based serialization.

**Cause**: A type is being serialized or deserialized by `System.Text.Json` without being registered in the source-generated `OutlookCliJsonContext.cs`. NativeAOT disables reflection-based serialization entirely (`JsonSerializerIsReflectionEnabledByDefault=false` in the `.csproj`), so every type that passes through `JsonSerializer` must have a source-generated serializer.

**Fix**: Add `[JsonSerializable]` attributes to `OutlookCliJsonContext.cs`:

```csharp
// In src/dotnet/Json/OutlookCliJsonContext.cs
[JsonSerializable(typeof(CalendarEventResponse))]
[JsonSerializable(typeof(List<CalendarEventResponse>))]    // Collection types too!
[JsonSerializable(typeof(GraphApiResponse<CalendarEventResponse>))]  // Generic wrappers!
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

**Prevention**: After adding any new DTO or model class, always:
1. Add the `[JsonSerializable]` attribute for the type and any collection/wrapper types
2. Publish the NativeAOT binary: `dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64`
3. Run the binary tests: `npx vitest run test/dotnet/native-binary.test.js`

### "SQLite provider not found"

**Symptom**:
```
System.TypeInitializationException: The type initializer for 'SQLitePCL.Batteries_V2' threw an exception.
 ---> System.InvalidOperationException: This is the 'bait' assembly... You need to call
 SQLitePCL.raw.SetProvider().
```

This crash occurs when the NativeAOT binary tries to open a database connection without explicit provider initialization.

**Cause**: In standard .NET, `SQLitePCL.Batteries_V2.Init()` uses reflection to discover and load the appropriate SQLite provider. NativeAOT strips this reflection-based discovery, so the provider must be set explicitly.

**Fix**: Ensure `raw.SetProvider(new SQLite3Provider_e_sqlite3())` is called before any database access. In outlook-cli, this is handled in `OperationsDb.InitProvider()`:

```csharp
// Must be called at program startup, before any DbConnection is opened
SQLitePCL.raw.SetProvider(new SQLitePCL.SQLite3Provider_e_sqlite3());
```

**Important**: This call must happen at program startup, before any `DbConnection` is opened. If it runs too late (e.g., lazily when the first database operation occurs), other code paths may have already triggered the type initializer and cached the failure.

### "Trim warnings" during publish

**Symptom**: Warnings during `dotnet publish` like:
```
warning IL2026: Member 'System.Text.Json.JsonSerializer.Serialize<T>(T)' requires unreferenced code.
 Using member 'MyType.GetProperties()' which has 'RequiresUnreferencedCodeAttribute'.
warning IL2072: 'type' argument does not satisfy 'DynamicallyAccessedMemberTypes.PublicConstructors'
```

**Cause**: NativeAOT's tree-shaking (trimming) analyzes code paths and removes code it determines is unused. When it encounters reflection-based patterns, it emits warnings because it cannot guarantee the reflected-over types will be preserved.

**Fix**: Depending on the warning:
- For JSON serialization warnings: Use the source-generated `OutlookCliJsonContext` (see above) instead of calling `JsonSerializer.Serialize<T>()` directly
- For reflection on specific types: Add `[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.All)]` to the relevant parameter or property
- For entire assemblies that must be preserved: Add to the `.csproj`:

```xml
<ItemGroup>
  <TrimmerRootAssembly Include="AssemblyName" />
</ItemGroup>
```

**Note**: The outlook-cli project pins trim warnings as errors (`<SuppressTrimAnalysisWarnings>false</SuppressTrimAnalysisWarnings>`) to catch these at build time rather than discovering them as runtime crashes. If you see trim warnings, they **must** be resolved before the code can be published.

### "JsonSerializer returns empty object"

**Symptom**: JSON output is `{}` or `[]` instead of the expected data. No exception is thrown — the serialization silently produces empty output.

**Cause**: Calling `JsonSerializer.Serialize(obj)` (without specifying the source-generated context) in a NativeAOT binary. Because reflection is disabled, the serializer has no metadata about the object's properties and produces an empty result.

**Fix**: Always use the source-generated context overload:

```csharp
// ❌ WRONG — produces {} in NativeAOT
var json = JsonSerializer.Serialize(mailMessage);

// ✅ CORRECT — uses source-generated serializer
var json = JsonSerializer.Serialize(mailMessage, OutlookCliJsonContext.Default.MailMessage);

// ✅ CORRECT — for generic/collection types
var json = JsonSerializer.Serialize(messages, OutlookCliJsonContext.Default.ListMailMessage);
```

This issue is particularly insidious because:
- No exception is thrown — the output just silently loses all data
- `dotnet run` works correctly (reflection fills in the metadata)
- Only the published NativeAOT binary is affected
- Tests using `dotnet run` will pass even when the code is wrong

Always verify serialization output with the published binary, not `dotnet run`.

## build.ps1 Walkthrough

The unified build script (`build.ps1`) orchestrates the complete build, test, and publish pipeline for outlook-cli. It requires PowerShell 7+ (`#Requires -Version 7.0`).

### Parameters

| Parameter | Values | Default | Description |
|---|---|---|---|
| `Target` | `node`, `dotnet`, `all` | `all` | Which implementation to build/test |
| `-Publish` | switch | off | Publish NativeAOT binaries after build+test |
| `-Runtime` | `win-x64`, `win-arm64`, `osx-arm64`, `linux-x64`, `all` | current platform | Target platform(s) for publish |
| `-TestOnly` | switch | off | Skip build steps, run tests only |
| `-NoBuild` | switch | off | Skip build step (useful with `-Publish` to skip rebuild) |
| `-Configuration` | `Debug`, `Release` | `Release` | Build configuration |

### Execution Flow

The script follows this execution order:

```
1. Parse parameters, determine current platform RID
2. If NOT -TestOnly:
   a. Node target? → npm install --prefer-offline --no-audit
   b. Node target? → npx vitest run
   c. Dotnet target? → dotnet build (Release)
   d. Dotnet target? → dotnet test (if test project exists)
3. If -TestOnly:
   a. Node target? → npx vitest run (skip install)
   b. Dotnet target? → dotnet test
4. If -Publish AND dotnet target:
   a. Resolve target RIDs (current platform, specified list, or all 4)
   b. For each RID: dotnet publish with NativeAOT
   c. Report binary size for each published binary
5. Print summary table (PASS/FAIL for each step)
6. Exit with code 1 if any step failed
```

### Example Invocations

**Run just the Node.js tests** (fastest feedback loop during development):
```powershell
.\build.ps1 node -TestOnly
# Output:
#   ═══════════════════════════════════════════════════
#     Node.js: Run tests
#   ═══════════════════════════════════════════════════
#   ... (vitest output) ...
#   [PASS] Node.js tests
```

**Full build and test, both implementations**:
```powershell
.\build.ps1 all
# Runs: npm install → npm test → dotnet build → dotnet test
# Time: ~45 seconds
```

**Build, test, and publish for current platform**:
```powershell
.\build.ps1 dotnet -Publish
# Runs: dotnet build → dotnet test → dotnet publish (NativeAOT, current RID)
# Time: ~45 seconds (build+test ~15s, publish ~30s)
```

**Publish for all platforms** (e.g., for a release):
```powershell
.\build.ps1 dotnet -Publish -Runtime all
# Publishes: win-x64, win-arm64, osx-arm64, linux-x64
# Time: ~2 minutes (4 × ~30s publish)
# Note: Cross-compilation works from any host OS
```

**Publish without rebuilding** (reuse existing build output):
```powershell
.\build.ps1 dotnet -Publish -NoBuild -Runtime win-x64
# Skips: dotnet build
# Runs: dotnet test → dotnet publish
```

### Error Handling

The script uses `$ErrorActionPreference = 'Stop'` and wraps each step in try/catch. If any step fails:
- The failure is recorded in the results table
- Subsequent steps are skipped (the exception propagates)
- The summary table still prints, showing which step failed
- The script exits with code 1

This means you can safely run `.\build.ps1 all -Publish` and trust that a zero exit code means everything passed.

### System.CommandLine

Uses `System.CommandLine` stable **2.0.5**. The C# project was upgraded from `System.CommandLine` 2.0.0-beta4 to the stable 2.0.5 release. If you're reading old Stack Overflow answers, blog posts, or documentation about System.CommandLine, be aware they almost certainly reference the beta API — the stable release has significant breaking changes.

Key API changes from beta4 → 2.0.5:
- **`SetHandler` → `SetAction`**: Beta4's `command.SetHandler((ctx) => { ... })` is replaced with `command.SetAction(parseResult => { ... })`. The handler receives a `ParseResult` instead of an `InvocationContext`.
- **`InvocationContext` → `ParseResult`**: All option/argument value access goes through `parseResult.GetValue(option)` instead of `ctx.ParseResult.GetValueForOption(option)`.
- **`IConsole` removed**: The beta `IConsole` abstraction is gone. Use `Console.Out` / `Console.Error` directly.
- **`command.AddOption()` → `command.Options.Add()`**: Registration uses collection properties instead of methods. Similarly, `command.AddCommand()` → `command.Subcommands.Add()` and `command.AddArgument()` → `command.Arguments.Add()`.
- **`AddGlobalOption` → `Recursive = true`**: Global options use `opt.Recursive = true` on the option itself instead of `command.AddGlobalOption(opt)`.
- **`Option` constructor**: Description is now a property, not a constructor parameter. Use `new Option<T>("--name") { Description = "desc" }`.

See `agents/COMMON-PITFALLS.md` §19 for the full migration table from beta4 to stable.

## Verifying a Complete Change

After making changes to both implementations, follow this full validation sequence. Skipping steps (especially the NativeAOT republish) is one of the most common sources of broken commits.

> **⚠️ MANDATORY: You MUST publish ALL binaries after EVERY code change.**
> The user's PATH resolves to published binaries — not debug builds or `dotnet run`.
> If you change code and forget to republish, the user runs stale binaries and your
> changes appear broken. This has caused real debugging sessions. **No exceptions.**

```powershell
# 1. Run all Node.js tests — establishes baseline
npm test
# Expected: ~750 tests pass. Any failures here are pre-existing or in your Node.js changes.

# 2. Build C# implementation — catches compile errors
dotnet build src\dotnet\OutlookCli.csproj
dotnet build src\bridge\Microsoft.M365Tool.Bridge.csproj

# 3. Publish NativeAOT CLI binary — CRITICAL: must be done after EVERY C# change
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
# Expected: ~10 MB binary at publish\win-x64\outlook-cli.exe
# This step takes 30-60 seconds. Do not skip it.

# 4. Publish COM Bridge binary — CRITICAL: must also be done after EVERY bridge change
dotnet publish src\bridge\Microsoft.M365Tool.Bridge.csproj -c Release -r win-x64 -o publish-bridge
# Expected: outlook-bridge.exe at publish-bridge\outlook-bridge.exe
# NOTE: Stop any running bridge process FIRST (.\bridge-stop.ps1) — file locks prevent overwrite.

# 5. Run all tests AGAIN — the dotnet/ tests now run against your freshly published binary
npm test
# Expected: All tests pass, including test/dotnet/native-binary.test.js

# 6. Verify both runtimes produce the same output for key commands
node bin\outlook-cli.js --version
publish\win-x64\outlook-cli.exe --version
# Both should print the same version string

# Or use the unified build script which does all of the above:
.\build.ps1 all -Publish
```

### Why Run Tests Twice?

The first `npm test` (step 1) validates your Node.js changes. The second `npm test` (step 4) validates the published NativeAOT binary. The binary test suite in `test/dotnet/native-binary.test.js` spawns the actual compiled binary and checks its output — so it must be freshly published to reflect your latest changes.

### Real-World Validation

After tests pass, test with a real Microsoft account if your changes touch authentication, Graph API calls, or output formatting. See `agents/REAL-WORLD-VALIDATION.md` for scenarios and expected output.
