# Common Pitfalls — outlook-cli

**Read this before making changes.** These are mistakes that have caused real bugs, wasted hours of debugging, and required rollbacks. Every item here comes from actual experience.

---

## 1. Forgetting to Republish the NativeAOT Binary

**The #1 most common mistake.**

After changing any file in `src/dotnet/`, you must republish:

```powershell
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
```

After changing any file in `src/bridge/` or `src/common/`, you must also republish the bridge:

```powershell
# IMPORTANT: Stop any running bridge first — file locks prevent overwrite
.\bridge-stop.ps1
dotnet publish src\bridge\Microsoft.M365Tool.Bridge.csproj -c Release -r win-x64 -o publish-bridge
```

The test suite at `test/dotnet/native-binary.test.js` runs against `publish/win-x64/outlook-cli.exe`. The user's PATH resolves to published binaries — not debug builds or `dotnet run`. If you forget to republish, you're testing old code and the user runs stale binaries. **This has caused real debugging sessions where "your fix" appeared broken because the published binary was outdated.**

**Rule**: After any C# or bridge change, always: build → publish both → test → verify published binaries.

---

## 2. Changing JSON Output Formats Without Updating ALL Tests

**This has caused real test failures.** When you change the structure of `--json` output (e.g., converting an array to a dictionary, renaming fields, changing nesting), you break:

1. **Unit tests** in `test/unit/` and `test/node/` that assert on the JSON shape
2. **Integration tests** in `test/integration/` that parse JSON output from the CLI binary
3. **Shared tests** in `test/shared/` that verify cross-runtime parity

**Example (real bug)**: `account list --json` was changed from `{ accounts: [...] }` (array) to `{ accounts: { alias: {...} } }` (dictionary). Integration tests called `.find()` and `.length` on the array — both broke with `TypeError: parsed.accounts.find is not a function`.

**Rule**: Before changing any `--json` output format:
1. Search ALL test files for references to the field being changed: `grep -r "accounts\." test/`
2. Update every test that depends on the old format
3. Run `npm test` AND verify integration tests pass if they touch the changed output
4. Remember that integration tests run against the **published binary** — rebuild before testing

---

## 3. Using 16-byte IV Instead of 12-byte for AES-GCM

.NET's `AesGcm` requires **exactly 12-byte** IVs. Node.js `crypto.createCipheriv` accepts 16 bytes but .NET will throw `ArgumentException`. The encrypted binary format is:

```
[salt:32 bytes] [iv:12 bytes] [authTag:16 bytes] [ciphertext:variable]
```

If you change anything in crypto, verify cross-runtime decryption works.

---

## 4. Using `Environment.MachineName` in C#

`Environment.MachineName` uppercases the hostname on Windows. Node.js `os.hostname()` preserves case. Since the hostname is part of the encryption passphrase, this breaks cross-runtime cache decryption.

**Correct**: `System.Net.Dns.GetHostName()`  
**Wrong**: `Environment.MachineName`

---

## 4. Missing `.js` Extension in ESM Imports

Node.js ESM requires file extensions. This will fail at runtime:

```javascript
// WRONG — will throw ERR_MODULE_NOT_FOUND
import { encrypt } from '../security/crypto';

// CORRECT
import { encrypt } from '../security/crypto.js';
```

---

## 5. Using `export default` in Node.js

The codebase uses **named exports only**. `export default` breaks the import pattern:

```javascript
// WRONG
export default function createClient() { ... }

// CORRECT
export function createClient() { ... }
```

---

## 6. Forgetting to Register Types in OutlookCliJsonContext

NativeAOT does not support reflection-based JSON serialization. If you add a new type that gets serialized, you must register it:

```csharp
// In OutlookCliJsonContext.cs
[JsonSerializable(typeof(YourNewType))]
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

Without this, the code compiles fine in Debug mode but **crashes at runtime** in the published NativeAOT binary with a missing metadata exception. This is especially insidious because `dotnet run` works but the published binary doesn't.

---

## 7. Using `program.parse()` Instead of `program.parseAsync()`

Commander.js `parse()` does not await async action handlers. If an async handler throws, it becomes an unhandled promise rejection and the process may exit with code 0 (success!) or produce no error output.

```javascript
// WRONG — async errors become unhandled rejections
program.parse(process.argv);

// CORRECT — properly awaits and propagates errors
await program.parseAsync(process.argv);
```

---

## 8. Not Clearing setTimeout After Login

The interactive login flow sets a safety timeout (e.g., 5 minutes). If you don't clear it on success, the process hangs for the full timeout duration after the user completes login.

```javascript
// Pattern: always clear on all exit paths
const timeout = setTimeout(() => { /* safety shutdown */ }, 5 * 60 * 1000);

try {
    const result = await doLogin();
    clearTimeout(timeout);  // <-- Don't forget this
    return result;
} catch (err) {
    clearTimeout(timeout);  // <-- Or this
    throw err;
}
```

Also: `server.close()` alone doesn't kill keep-alive connections. Use `server.closeAllConnections()` (Node 18.2+).

---

## 9. Swallowing Network Errors in acquireTokenSilently

MSAL's `acquireTokenSilent` can fail for two very different reasons:
- **Auth expired** (user needs to re-login) → return null with a reason code
- **Network failure** (DNS, timeout, connection refused) → **must rethrow**

If you catch all errors and return null, network failures look like auth expiry and the user gets "please re-login" when they actually have a network problem.

```javascript
// WRONG — treats network errors as auth errors
try {
    return await msalClient.acquireTokenSilent(request);
} catch (err) {
    return null;  // User sees "re-login" for network failures
}

// CORRECT — only return null for known reauth cases
try {
    return await msalClient.acquireTokenSilent(request);
} catch (err) {
    if (err instanceof InteractionRequiredAuthError) {
        return { result: null, reason: 'interaction_required' };
    }
    throw err;  // Network errors propagate up
}
```

---

## 10. Testing Against Mocks Only

Mocks test your logic but miss integration bugs:

- Mocked `fetch` always returns clean JSON. Real Graph API returns HTML error pages for some 5xx errors.
- Mocked MSAL always succeeds or fails cleanly. Real MSAL has race conditions with cache files.
- Mocked encryption is instant. Real PBKDF2 takes 300ms and reveals timing issues.
- Mocked servers close instantly. Real servers with keep-alive connections hang.

**After making changes to auth, network, encryption, or error handling, always do a real-world smoke test.** See [REAL-WORLD-VALIDATION.md](REAL-WORLD-VALIDATION.md).

---

## 11. Assuming Personal Microsoft Accounts Return JWTs

Microsoft Graph returns **opaque (non-JWT) access tokens** for personal Microsoft accounts (@outlook.com, @hotmail.com, @live.com). These are encrypted blobs, not three-part JWTs.

Token validators must handle this:

```javascript
function decodeJwtPayload(token) {
    const parts = token.split('.');
    if (parts.length !== 3) return null;  // Opaque token — not a JWT
    // ... decode parts[1]
}
```

If your validation code assumes all tokens are JWTs, it will crash for personal accounts.

---

## 12. PowerShell `#` Treats CLI Arguments as Comments

PowerShell interprets `#` as the start of a comment. If your CLI displays message numbers as `#1`, `#2`, `#3` and the user types `outlook-cli mail read #2`, PowerShell silently drops everything from `#2` onward. The command receives no message ID argument.

**Symptoms**: "messageId is required" error when the user clearly typed an ID.

**Prevention**: Never use `#` prefix in displayed IDs. Use bare numbers (`1`, `2`, `3`). The `resolveId()` function in both Node.js (`src/node/output/last-results.js`) and C# (`src/dotnet/Output/LastResults.cs`) strips `#` if present for backward compatibility, but the display should never suggest `#N` syntax.

```powershell
# These all work:
outlook-cli mail read 2
outlook-cli mail read "2"

# This FAILS silently — #2 is eaten by PowerShell's comment parser:
outlook-cli mail read #2
```

---

## 13. Not Handling `Retry-After` on 429 Responses

Microsoft Graph rate-limits aggressively. When you get a 429, you **must** wait for the duration specified in the `Retry-After` header. Immediately retrying will get you throttled harder.

```javascript
if (response.status === 429) {
    const retryAfter = parseInt(response.headers.get('Retry-After') || '5', 10);
    await new Promise(r => setTimeout(r, retryAfter * 1000));
    // Then retry
}
```

---

## 14. Making Graph API Calls Without `userPath`

All Graph API calls must use `client.userPath` (Node.js) or `client.UserPath` (C#) as the base path. This returns `/me` for the user's own account or `/users/{email}` for delegate access.

```javascript
// WRONG — only works for own account
const url = `/me/messages/${id}`;

// CORRECT — works for both own and delegate
const url = `${client.userPath}/messages/${id}`;
```

---

## 15. Adding `Mail.ReadWrite.All` to Scopes

**`Mail.ReadWrite.All` is a FORBIDDEN scope.** It grants application-level access to every mailbox in an organization. The token validator will reject tokens with this scope, and any code that requests it will fail.

`Mail.Send` and `Mail.Send.Shared` are both allowed. Check `src/node/security/token-validator.js` and `src/dotnet/Security/TokenValidator.cs` for the full list.

---

## 16. Forgetting Config File Overrides Env Vars

Config resolution order: defaults → env vars → **config file** → account settings → CLI flags.

The config file (`~/.outlook-cli/config.json`) **intentionally overrides** environment variables. This is by design (see `Object.assign` in `src/node/config.js`). Don't assume `OUTLOOK_CLI_CLIENT_ID` always wins — a config file setting overrides it.

If you see a value being used that doesn't match your environment variable, check `~/.outlook-cli/config.json` first. This is counterintuitive since most tools use env vars to override config files, but outlook-cli inverts this so that explicit local configuration wins.

---

## 17. Short IDs Are Ephemeral and Global

The short ID system (`mail read 1` instead of `mail read AAMkAGI2...`) uses `~/.outlook-cli/last-results.json` as a mapping file. Key behaviors that cause confusion:

- **Overwritten on every list command**: `mail inbox` overwrites the mapping, then `mail search "foo"` overwrites it again. ID `1` now refers to the first search result, not the first inbox message.
- **Single global file**: If two terminal windows run inbox queries simultaneously, they clobber each other's mapping. There's no per-session or per-process isolation.
- **When to use full IDs**: For scripts, automation, or multi-window workflows, always use the full Graph message ID. Short IDs are a convenience for interactive single-window use only.

```bash
# This works if you just ran inbox:
outlook-cli mail read 1

# But if you ran search after inbox, '1' now refers to the first SEARCH result
outlook-cli mail search "meeting"   # Overwrites last-results.json
outlook-cli mail read 1             # Reads first search result, not first inbox message
```

---

## 18. Not Testing Both Node.js AND C# Implementations

The most insidious bugs are commands that exist in Node.js but were never ported to C#. The `log` command was missing from C# for an extended period and nobody noticed because:

1. The parity test only checked `auth, account, mail, calendar, contacts` — it didn't check `log` or `watch`
2. Developers tested with Node.js and assumed C# "just works"
3. The C# binary compiled fine — a missing command doesn't cause a build error

**Rules**:
- After adding any command to Node.js, always add the equivalent to C#'s `Program.cs`
- After adding any command to C#, always add it to the parity check in `test/dotnet/native-binary.test.js`
- When making changes, build and run both: `npm test` AND `dotnet publish ... && publish\win-x64\outlook-cli.exe --help`

---

## 19. System.CommandLine API Differences (Beta vs Stable)

The C# project was upgraded from System.CommandLine `2.0.0-beta4` to stable `2.0.5`. The API changed significantly. If you see old code examples or documentation referencing the beta patterns, use the stable equivalents:

| Beta4 Pattern | Stable 2.0.5 Pattern |
|---|---|
| `command.SetHandler(async (context) => { ... })` | `command.SetAction(async (parseResult) => { ... })` |
| `context.ParseResult.GetValueForOption(opt)` | `parseResult.GetValue(opt)` |
| `context.ParseResult.GetValueForArgument(arg)` | `parseResult.GetValue(arg)` |
| `command.AddOption(opt)` | `command.Options.Add(opt)` |
| `command.AddCommand(sub)` | `command.Subcommands.Add(sub)` |
| `command.AddArgument(arg)` | `command.Arguments.Add(arg)` |
| `rootCommand.AddGlobalOption(opt)` | `opt.Recursive = true; rootCommand.Options.Add(opt)` |
| `new Option<T>(name, description)` | `new Option<T>(name) { Description = description }` |
| `new Option<T>(name, () => default, desc)` | `new Option<T>(name) { Description = desc, DefaultValueFactory = _ => default }` |
| `context.ExitCode = 1` | `Environment.ExitCode = 1` |
| `rootCommand.InvokeAsync(args)` | `rootCommand.Parse(args).InvokeAsync()` |

---

## 20. NativeAOT Binary Works in Debug but Crashes in Release

A common pattern: code compiles and runs fine with `dotnet run`, but the published NativeAOT binary crashes. This happens because:

1. **Missing JSON types**: `JsonSerializer.Serialize(obj)` works with reflection in debug but NativeAOT has `JsonSerializerIsReflectionEnabledByDefault=false`. Every serialized type needs an entry in `OutlookCliJsonContext.cs`.
2. **Missing SQLite provider**: NativeAOT trims unused code. Without `raw.SetProvider(new SQLite3Provider_e_sqlite3())` called before any database access, the native binary throws a missing provider exception.
3. **Trimming warnings**: Suppress trimming warnings for SQLitePCLRaw assemblies in the `.csproj` (`TrimmerRootAssembly` entries).

**Always test with the published binary** (`publish\win-x64\outlook-cli.exe`), not `dotnet run`.

---

## 21. Watch Mode Process Managers Kill "Idle" Processes

Process managers (systemd, PM2, Docker health checks) may kill the watch process if it appears idle between polling intervals. The 30-60 second delta query interval means the process does nothing for extended periods.

**Solution**: The watch implementation emits periodic heartbeat events (a JSON `{"type":"heartbeat"}` line in JSONL mode, or a silent timer reset) to signal it's still alive. If running under a process manager, configure a generous timeout (at least 2× the polling interval).

---

## 22. Option Descriptions Passed as Aliases in System.CommandLine

In System.CommandLine 2.0.5, the `Option<T>` constructor is `new Option<T>(name, params string[] aliases)`. If you accidentally pass a description string as the second argument, it becomes an alias:

```csharp
// WRONG — "Filter by account" becomes an alias, crashes on whitespace validation
var opt = new Option<string>("--account", "Filter by account");

// CORRECT — Description is a property, not a constructor parameter
var opt = new Option<string>("--account") { Description = "Filter by account" };
```

This is especially easy to miss because the beta4 API used `new Option<T>(name, description)` — the exact pattern that now breaks.

---

## 23. Cross-Runtime JSON Shape Differences in Integration Tests

Node.js and C# return DIFFERENT JSON shapes for some operations. If you write a test that works on Node.js, it may fail on C# (and vice versa). Common differences:

| Operation | Node.js shape | C# shape |
|-----------|---------------|----------|
| `mail flag` | `{success: true, flagged: true}` | `{flag: {flagStatus: "flagged"}, ...}` |
| `mail mark-read` | `{success: true, isRead: true}` | `{isRead: true, id: "AAMk..."}` |
| `mail move` | `{success: true, newId: "AAMk..."}` | `{id: "AAMk...", subject: "..."}` |
| `mail delete` | `{success: true, deleted: true}` | `{success: true, ...}` |
| `doctor --json` | `{checks: [{status: "pass"}]}` | `{checks: [{status: "ok"}]}` |

**Write assertions that accept both shapes:**
```javascript
// WRONG — only works for Node.js
expect(result.success).toBe(true);

// CORRECT — works for both runtimes
expect(result.success === true || result.id).toBeTruthy();
const id = result.messageId ?? result.id;
```

---

## 24. Vitest afterAll Hook Timeout (10 Seconds Default)

Vitest's default `hookTimeout` is **10 seconds**. Integration test cleanup hooks (afterAll) that delete multiple messages via Graph API easily exceed this — each deletion takes 1-2 seconds plus throttle pauses.

If afterAll is killed mid-cleanup, stale test messages accumulate in the test account. The timeout is silent — no error message, just abandoned cleanup.

**Always pass E2E_SUITE_TIMEOUT as the second argument:**
```javascript
// WRONG — uses default 10s timeout, cleanup may be killed
afterAll(async () => { ... });

// CORRECT — generous timeout for API-based cleanup
afterAll(async () => { ... }, E2E_SUITE_TIMEOUT);  // 15 minutes
```

---

## 25. C# Exit Code Swallowed by InvokeAsync

Setting `Environment.ExitCode = 1` inside a System.CommandLine `SetAction` handler does NOT guarantee the process exits with code 1. `InvokeAsync()` returns its own result (typically 0 if the handler didn't throw), and that's what `Main` returns.

**Fix in Program.cs:**
```csharp
var result = await rootCommand.Parse(args).InvokeAsync();
return result != 0 ? result : Environment.ExitCode;
```

Without this, commands that set `Environment.ExitCode = 1` for Graph API errors still exit with code 0, and integration tests that check `result.code !== 0` will fail.

---

## 26. Windows File I/O — AtomicFileHelper Is Mandatory for Shared State Files

**The #2 most common cause of .NET test failures (after forgetting to republish).**

On Windows, `File.WriteAllText` and `File.WriteAllBytesAsync` hold exclusive file locks during writes. When integration tests run CLI commands back-to-back, process handles are not released instantly after exit. This causes:

1. **"File in use" errors**: The next CLI process can't read a file the previous process just wrote.
2. **Partial reads**: A reader arrives mid-write and sees incomplete JSON → parse error → corrupted state.

**Rule**: All shared state files in `~/.outlook-cli/` must use `AtomicFileHelper` for reads AND writes. This includes:
- `cache-{alias}.enc` (token cache — MOST CRITICAL)
- `last-results.json` (short ID mapping)
- `accounts.json`, `aliases.json`, `page-state.json`, `delta-{alias}.json`, `.last-version.json`

**Never use** `File.WriteAllText`, `File.WriteAllBytesAsync`, or `File.ReadAllText` for these files. See `AtomicFileHelper.cs` for the full rationale and implementation.

---

## 27. Token Cache Corruption Cascade — The Silent Killer

If `cache-{alias}.enc` is corrupted (partial write, locked file, truncated content), MSAL reads an empty/invalid cache, silently starts fresh, and `GetAccountsAsync()` returns nothing. This causes:

1. `AcquireTokenSilently` returns null (no cached account)
2. GraphClient throws `AUTH_NO_TOKEN`
3. **Every subsequent test fails** because the cache no longer contains valid tokens

This is a cascade failure — one corrupted write takes out ALL remaining tests in the suite. The fix is atomic writes (write to temp file, then `File.Replace`) so readers never see a partial file.

**Symptom**: Tests pass individually but fail in bulk. First 5-10 tests pass, then everything after fails with `AUTH_NO_TOKEN`.

**Root cause**: Always a non-atomic write to the token cache file.

---

## 28. File.Replace vs File.Move — NTFS Atomic Write Patterns

- `File.Replace(source, dest, backup)` is the preferred atomic swap on NTFS when the target already exists. It atomically replaces the target file with the source.
- `File.Move(source, dest)` is atomic for first-write scenarios (target doesn't exist yet).
- `File.Move(source, dest, overwrite: true)` is NOT guaranteed atomic — it may delete-then-move as two operations.

**Rule**: Use `File.Replace` when the target exists, `File.Move` when it doesn't. This is exactly what `AtomicFileHelper.ReplaceWithRetry` does. Don't roll your own.

---

## 29. FileShare.ReadWrite|Delete — Safe Reads of Shared State Files

`File.ReadAllText` opens files with `FileShare.Read` only — it does NOT share delete access. This means a concurrent writer doing `File.Replace` (which needs to delete/rename the old file) is BLOCKED by the reader.

**Fix**: Open files with `FileShare.ReadWrite | FileShare.Delete`:
```csharp
// WRONG — blocks concurrent atomic writers
var text = File.ReadAllText(path);

// RIGHT — allows concurrent File.Replace to proceed
using var stream = new FileStream(path, FileMode.Open, FileAccess.Read,
    FileShare.ReadWrite | FileShare.Delete);
using var reader = new StreamReader(stream);
var text = reader.ReadToEnd();
```

This is what `AtomicFileHelper.ReadAllTextSafe` does. Use it for all shared state file reads.

---

## 30. WHY Comments Standard — Document Intent, Not Just Behavior

Every non-trivial code block must explain WHY it exists, WHY a specific approach was chosen, and WHY alternatives were rejected. Comments should answer these questions:

1. **WHY does this code exist?** What problem does it solve?
2. **WHY this approach?** What alternatives were considered and rejected?
3. **WHY was this not obvious initially?** If a fix was needed, what was the original misunderstanding?

**Gold standard**: See `AtomicFileHelper.cs` — every constant, method, and design decision has a WHY comment.

**Bad**: `// Write to file` (describes WHAT, which is already obvious from the code)
**Good**: `// WHY AtomicFileHelper instead of File.WriteAllText: exclusive locks during writes block concurrent readers during integration tests. See AtomicFileHelper.cs for the full rationale.`

---

## 31. Vitest 4 Configuration — fileParallelism Replaces poolOptions

Vitest 4 removed `poolOptions.forks.singleFork`. Using it produces `DEPRECATED` warnings and may be ignored:

```javascript
// WRONG — deprecated in Vitest 4, silently ignored
poolOptions: { forks: { singleFork: true } }

// RIGHT — Vitest 4 replacement
fileParallelism: false   // runs test files sequentially
pool: 'forks'            // still needed for process isolation between files
```

Both Node.js and .NET tests require sequential execution because they share state files (`last-results.json`, `page-state.json`, `accounts.json`). Parallel file execution causes intermittent failures.

---

## 26. Graph Eventual Consistency in Integration Tests

After a write operation (send, create event), the item may NOT be immediately visible in queries:

| Operation | Typical delay | Worst case |
|-----------|--------------|------------|
| Send self-email → inbox search | 3–5 seconds | 2 minutes |
| Create event → calendarView | 5–10 seconds | 60 seconds |
| Move message → folder listing | 1–3 seconds | 10 seconds |

**Always use `pollUntil()` after writes, never assume immediate visibility.**

For calendar events, use `calendar week` (broader window) instead of `calendar today` to avoid timezone edge-cases at midnight where the event might technically be "tomorrow" in UTC.

---

## 27. Read-Only Account Write Guard Must Be in Both Runtimes

When adding or modifying write commands, the read-only write guard must be present in **both** Node.js and C#. The guard must run **before** any Graph API call to provide fast failure with a clear error message.

**Node.js pattern** (in `src/node/cli/mail.js` and `calendar.js`):
```javascript
import { assertWriteAllowed } from '../security/write-guard.js';

// At the top of every write command handler:
assertWriteAllowed(accountAlias, 'send draft');
```

**C# pattern** (in `Program.cs`):
```csharp
// At the top of every write command's try block, before BuildClient:
AssertWriteAllowed(acct, "send draft");
var client = BuildClient(acct, asEmail);
```

Write commands that need guards: `mail send`, `mail draft`, `mail reply`, `mail forward`, `mail move`, `mail flag`, `mail mark-read`, `mail delete`, `calendar create`, `calendar delete`.

If you add a new write command, add the guard immediately — the integration test at `test/integration/account-readonly.test.js` will catch missing guards.

---

## 28. Per-Account MSAL Scopes Must Flow Through to AcquireTokenSilently

The `AcquireTokenSilently` call must use per-account scopes, not the global default. This is critical for read-only accounts — if the silent token refresh uses full scopes but the original login used read-only scopes, the refresh will fail.

**Node.js**: `GraphClient.getToken()` passes `scopeOptions` through to `acquireTokenSilently()`.
**C#**: `GraphClient.GetTokenAsync()` passes `_accountConfig` to `MsalClientFactory.AcquireTokenSilently()`.

If you change the scope resolution logic, verify that `auth login` and `GraphClient` both use `GetScopesForAccount()` consistently.

---

## 29. listMessages/searchMessages Return Objects, Not Arrays

As of the pagination upgrade, `listMessages()` and `searchMessages()` return `{ messages, nextLink, count }` objects in Node.js, and `(JsonElement? Messages, bool HasNextLink)` tuples in C#. **Not plain arrays.**

If you write code that does `const msgs = await listMessages(...); msgs.forEach(...)`, it will crash. Use `result.messages` to get the array.

```javascript
// WRONG — result is an object, not an array
const result = await listMessages(client);
result.forEach(msg => console.log(msg.subject));  // TypeError

// CORRECT
const result = await listMessages(client);
result.messages.forEach(msg => console.log(msg.subject));
```

---

## 30. Commander.js Default Values Suppress Auto-Detection

Don't set default values on Commander.js options if the presence/absence of the option drives behavior. The `--body-content-type` option had `'Text'` as a default, which made `options.bodyContentType` always truthy, suppressing auto-detection from file extensions.

```javascript
// WRONG — default value makes auto-detection unreachable
.option('--body-content-type <type>', 'Content type', 'Text')

// CORRECT — no default; resolveBody() handles the fallback
.option('--body-content-type <type>', 'Content type')
```

The auto-detection logic in `resolveBody()` checks `!options.bodyContentType` before inferring HTML from `.html`/`.htm` extensions.

---

## 31. Page State and Short IDs Are Independent Files

Pagination state (`~/.outlook-cli/page-state.json`) and short ID mapping (`~/.outlook-cli/last-results.json`) are **separate files with different lifecycles**:

- `last-results.json`: Overwritten by every `inbox` or `search` command. Maps `1 → AAMkAG...`
- `page-state.json`: Tracks cursor position per command. Updated (not overwritten) by inbox/search.

When implementing `--page next`, the short IDs update to reflect the new page's messages, but the page cursor continues from where it left off. Don't confuse the two systems.

## 32. Soak Tests Must Use OUTLOOK_CLI_TEST_ACCOUNT

Integration soak tests (`test/integration/soak/`) use the Node.js modules directly (not CLI spawning). They previously used `loadConfig()` + `createGraphClient('default', ...)`, which fails when no "default" alias exists. **Always use `resolveAccount(process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'default')` to get the correct account config.** This matches how the CLI commands resolve accounts.

## 33. Telemetry Requires SQLite for Cross-Invocation Persistence

The telemetry ring buffer is in-memory — it's lost when the process exits. For `telemetry show` to display events from previous commands, events must be flushed to SQLite via `collector.stop()` at command completion. The DB is wired lazily in the action wrapper (async context), not at startup (sync `createProgram()`). Without this, `telemetry show` always reports "No events."

## 34. Telemetry DB Uses snake_case, JS Objects Use camelCase

The SQLite telemetry table uses `duration_ms`, `graph_endpoint`, `graph_status_code` (snake_case), but the JavaScript telemetry events use `durationMs`, `graphEndpoint`, `graphStatusCode` (camelCase). The `export()` method in `collector.js` maps between these formats. If you add new telemetry fields, you must update both the `flush()` (JS→DB) and `export()` (DB→JS) methods, or the field will be silently lost.

## 35. C# Regex Must Use Source Generators for NativeAOT

In the C# implementation, all regex patterns must use `[GeneratedRegex(...)]` source generators (partial methods). Runtime `new Regex(...)` compiles correctly in debug builds but causes trimming warnings and potential failures in NativeAOT published binaries. See `src/dotnet/Output/HtmlToText.cs` for the correct pattern with 25+ source-generated regexes.

## 36. HTML-to-Text Conversion Only in Text Format

The HTML-to-text converter (`html-to-text.js`, `HtmlToText.cs`) only runs when rendering in text format. JSON and HTML output formats preserve the original HTML body unchanged. This is intentional — programmatic consumers (agents, scripts) need the raw HTML. The converter is triggered in `formatter.js`/`OutputFormatter.cs` based on the body's `contentType` field or by detecting HTML tags with `isHtml()`.

## 37. Attachment Size Limit is 3MB for Inline Uploads

Microsoft Graph API limits inline attachment uploads (base64 in request body) to 3MB. Files larger than 3MB require upload sessions (`createUploadSession`). The CLI checks file size before uploading and rejects files over 3MB with a clear error. Do not simply increase the limit — Graph will return 413. For large files, implement upload session support.

See: `src/node/cli/mail.js` (`--attach` handler), `src/node/graph/mail.js` (`addAttachment`, `createUploadSession`)

## 38. C# OutputFormatter Requires Triple Switch Updates

When adding a new entity type to output formatting, you must add it to ALL THREE format switches in `OutputFormatter.cs` (text, markdown, html). Missing one causes that format to silently fall through to `Generic()`, which produces unhelpful output. Test all three formats when adding entity types.

See: `src/dotnet/Output/OutputFormatter.cs` — the three dispatch switch expressions near the end of the file.

## 39. System.CommandLine DefaultValueFactory Syntax

In System.CommandLine, `() => "."` lambda syntax does NOT work for setting Option default values. You must use the `DefaultValueFactory = _ => "."` property initializer. This is a subtle API difference that compiles fine but doesn't actually set the default.

See: `src/dotnet/Program.cs` (e.g., `--output-dir` option on `download-attachment`).

## 40. Always Update docs/usage/ When Adding Commands

Every CLI command, flag, and option must be documented in `docs/usage/`. The usage docs are the user-facing reference and are expected to be copy-paste ready. When adding or modifying a command:
1. Add the command section with description, syntax, example, and options table
2. Update the short ID reference if the command produces or consumes message IDs
3. Add a workflow example if the command fits into a multi-step pattern
4. Keep sample output realistic — use friendly IDs (1, 2, 3), real-looking subjects and senders

See: `docs/usage/mail.md` for the standard format.

## 41. Always Republish NativeAOT After C# Changes

After any C# code changes, always republish the NativeAOT binary:
```bash
dotnet publish src\dotnet -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
```
Then verify the published binary works (not just `dotnet run`). NativeAOT trimming can silently remove code that works fine in debug builds. Always test with the published binary before committing.

## 42. File Permissions Are Best-Effort on Windows

The `setRestrictivePermissions()` and `ensureDirectoryPermissions()` functions set Unix file permissions (chmod 600/700) for cache files and the config directory. On Windows, these are no-ops wrapped in try/catch because Windows uses ACLs inherited from the home directory. Do not add Windows-specific ACL code — it would require native dependencies and the encrypted cache already provides adequate protection.

See: `src/node/auth/token-cache.js`, `src/dotnet/Auth/TokenCacheHelper.cs`

## 43. Adding MSAL Scopes Breaks Existing Tokens — REQUIRES RE-AUTH

**This is a breaking change for existing users.** When you add new scopes to the MSAL scope list (e.g., `Files.Read`, `Files.ReadWrite`), every existing cached token becomes invalid because:

1. User logged in with scopes `[A, B, C]` — token cached with those scopes
2. Code now requests scopes `[A, B, C, D, E]` via `acquireTokenSilent`
3. MSAL compares: cached token has `[A, B, C]` but request asks for `[A, B, C, D, E]`
4. MSAL throws `InteractionRequiredAuthError` (Node.js) or `MsalUiRequiredException` (C#)
5. User sees "Re-authentication required" and must run `auth login` again

**There is no automatic scope upgrade.** MSAL does not incrementally consent — it's all-or-nothing.

**When adding scopes, you MUST:**
- Document the re-auth requirement in the commit message and release notes
- Add a migration note to `docs/usage/errors.md` explaining what happened and why
- Consider adding a version check that detects the scope mismatch and shows a targeted message like: "New permissions required (Files.Read). Run `outlook-cli auth login --account <alias>` to grant access."
- Update `docs/self-hosting.md` if the Azure App Registration needs new API permissions configured

**The error message users see is clear** (GraphClient handles `interaction_required`), but the *reason* is not obvious. Users don't know that a code update changed the scope list.

See: `src/node/auth/msal-client.js:33-50` (Node.js scopes), `src/dotnet/Auth/MsalClientFactory.cs:37-52` (C# scopes), `src/node/graph/client.js:111-130` (error handling)

## 44. OneDrive/Files Scopes Are Opt-In — Not in Default Scope List

Unlike Mail and Calendar scopes, `Files.Read` and `Files.ReadWrite` are **not** included in the default MSAL scope list. This is intentional:

1. Most users' Azure App Registrations don't have Files permissions configured
2. Requesting unconfigured scopes causes `AADSTS70000` — Azure rejects the *entire* token request
3. This breaks ALL commands, not just drive commands — the user can't even read email

**When adding optional features that need new scopes:**
- Add the scope constants as a separate exported array (e.g., `DRIVE_SCOPES`)
- Do NOT add them to the default `SCOPES` or `READ_ONLY_SCOPES` arrays
- Document the Azure Portal setup steps in `docs/self-hosting.md`
- The `drive` commands should check for Files scopes and give a helpful error if they're missing

See: `src/node/auth/msal-client.js` — `DRIVE_SCOPES` array, `src/dotnet/Auth/MsalClientFactory.cs` — `DriveScopes` array

## 45. Microsoft Rate Limits on Token Requests (AADSTS70000 Abuse Detection)

Rapid repeated token requests (e.g., calling `acquireTokenSilent` in a tight loop, or many failed auth attempts) can trigger Microsoft's abuse detection:

- Error: `AADSTS70000: User account is found to be in service abuse mode`
- Error code: `invalid_grant` (same code as expired tokens — must check message text)
- Cooldown: 5–10 minutes before the account can request tokens again

**This is NOT a token expiry issue.** The fix is to wait, not to re-authenticate.

**Prevention:**
- Don't call `acquireTokenSilent` on every CLI invocation if you have a cached access token
- GraphClient already caches tokens in-memory with a 60-second buffer (`_cachedToken`, `_tokenExpiry`)
- In scripts, add delays between CLI calls or batch operations into a single invocation

See: `src/node/auth/msal-client.js` — `rate_limited` reason, `src/node/graph/client.js` — `AUTH_RATE_LIMITED` error code

---

## COM Bridge Pitfalls

### Pitfall: Bridge not running when CLI connects

**Symptoms:** `ECONNREFUSED` errors when running CLI commands with a bridge account.

**Why it happens:** Unlike Graph API (always available), the bridge is a local process that must be manually started on the host machine. If Outlook isn't running or the bridge process crashed, connections fail.

**Prevention:**
- Set up the bridge as a Task Scheduler task (at logon) — see `docs/self-hosting.md` §18
- Use the `/health` endpoint for monitoring
- Bridge must run in an interactive user session (COM requires a desktop)

### Pitfall: Mismatched bridge secrets

**Symptoms:** `401 Unauthorized` on every request. HMAC verification fails silently.

**Why it happens:** The `bridgeSecret` in the CLI's `accounts.json` must exactly match the `bridgeSecret` in the bridge's `bridge.json`. A single character difference causes all HMAC signatures to fail.

**Prevention:**
- Generate the secret once and copy it to both configurations
- Test with `curl` to the bridge's `/health` endpoint (no auth required) to verify the bridge is reachable before debugging auth

### Pitfall: NativeAOT warnings in bridge providers

**Symptoms:** IL2026/IL3050 warnings when building the CLI project.

**Why it happens:** Bridge provider code in `src/dotnet/Providers/Bridge*.cs` runs inside the NativeAOT CLI binary. Using `JsonSerializer.Serialize<T>()` with anonymous types or reflection-based serialization triggers AOT warnings.

**Fix:** Use `JsonObject` + `ToJsonString()` instead of anonymous objects for all POST bodies in bridge providers. Cast `JsonObject` to `JsonNode` when adding to `JsonArray`.

See: `src/dotnet/Providers/BridgeMailProvider.cs` — all POST body construction uses JsonObject

### Pitfall: COM route ordering in mock bridge server

**Symptoms:** Bridge mock server tests fail with "data is not an array" or "data.value is undefined".

**Why it happens:** The mock bridge server uses `path.match(/^\/api\/mail\/[^/]+$/)` for single-message reads. If this pattern is checked BEFORE specific paths like `/api/mail/folders` or `/api/mail/search`, it matches "folders" and "search" as message IDs.

**Fix:** Always check explicit path matches (`path === '/api/mail/folders'`) before regex patterns in the mock server router.

See: `test/unit/bridge/mock-server.test.js` — route ordering comments

---

## 46. Bridge --help Flag Causes Full Startup

**Symptoms:** Running `outlook-bridge.exe --help` loads config, connects to Outlook COM, binds port, then fails if port is in use.

**Why it happens:** Bridge had no command-line argument parsing. ALL arguments were passed through to ASP.NET Core, which doesn't handle --help for custom applications.

**Fix:** Parse --help/--version/etc. BEFORE any initialization (config load, COM connect, port bind). Exit immediately after printing help.

**See:** `src/bridge/Program.cs` lines 34-76

---

## 47. ASP.NET Core Framework Logs Expose Raw Stack Traces

**Symptoms:** Multi-page .NET stack trace dumped to console on errors (e.g., port-in-use), even though the application has proper catch blocks.

**Why it happens:** `SetMinimumLevel(LogLevel.Warning)` still allows Error/Critical. Microsoft.Extensions.Hosting logs the exception at Error level BEFORE the application's catch blocks execute.

**Fix:** Use category-level filters: `AddFilter("Microsoft.Extensions.Hosting", LogLevel.None)` and `AddFilter("Microsoft.AspNetCore", LogLevel.None)`. The application's own catch blocks provide user-friendly messages.

**See:** `src/bridge/Program.cs` lines 127-134

---

## 48. LibraryImport Does NOT Auto-Append W/A for Unicode Win32 Functions

**Symptoms:** `EntryPointNotFoundException` at runtime when calling Win32 functions via LibraryImport (e.g., PeekMessage, DispatchMessage).

**Why it happens:** Unlike `[DllImport]` which auto-appends "W" (Unicode) or "A" (ANSI) based on CharSet, `[LibraryImport]` requires explicit `EntryPoint="PeekMessageW"`. This is a breaking behavioral difference between DllImport and LibraryImport.

**Fix:** Always specify `EntryPoint` explicitly: `[LibraryImport("user32.dll", EntryPoint = "PeekMessageW")]`

**See:** `src/bridge/Com/StaDispatcher.cs` lines 231-240

---

## 49. .NET Watch Command Shows Unhandled Stack Traces on Network/Auth Errors

**Symptoms:** Watch mode (`outlook-cli watch`) dumps raw `InvalidOperationException` or `HttpRequestException` stack traces instead of user-friendly error messages.

**Why it happens:** `GraphClient.GetTokenAsync` and network calls in watch loops weren't wrapped in try/catch. The watch polling loop let exceptions propagate to the top-level handler.

**Fix:** Wrap every external call in watch loops with try/catch. Translate `HttpRequestException` to "Network error: ..." and `MsalUiRequiredException` to "Authentication expired. Run auth login..."

**See:** `src/dotnet/Program.cs` watch command section, `src/node/watch/watcher.js`

---

## 50. Token Cache Corruption From Node.js/C# Hostname Case Mismatch

**Symptoms:** C# can't decrypt token cache files encrypted by Node.js (or vice versa). User must re-authenticate after switching between runtimes.

**Why it happens:** `Environment.MachineName` returns UPPERCASE (e.g., `MYWORKSTATION`), `os.hostname()` preserves original case (e.g., `MyWorkstation`). PBKDF2 key derivation uses hostname → different keys → decryption fails.

**Fix:** Always lowercase hostname in both runtimes. C# uses `Dns.GetHostName()` (preserves case like Node.js). Both should normalize to lowercase before key derivation.

**See:** `src/node/security/crypto.js`, `src/dotnet/Security/CryptoService.cs`, agents/COMMON-PITFALLS.md §4

---

## 51. Vitest Mock Hoisting Warnings Become Errors in Future Versions

**Symptoms:** Build output shows deprecation warnings like "vi.mock() called inside describe() — this will be an error in vitest N".

**Why it happens:** Vitest hoists `vi.mock()` calls to the top of the file at compile time. When placed inside `describe()`, the hoisting behavior may produce unexpected results. Future versions will make this an error.

**Fix:** Move all `vi.mock()` calls to the top level of the test file, before any `describe()` blocks.

**See:** Vitest migration guide, `test/node/` mock patterns

---

## 52. Skipped Tests Show No Reason — CI/Users Can't Diagnose

**Symptoms:** Build output shows "28 skipped" with zero explanation of WHY each test was skipped.

**Why it happens:** Integration tests use `skipIf(!process.env.OUTLOOK_CLI_E2E)` without a message. Vitest's default reporter shows skip count but not reasons.

**Fix:** Always provide a reason: `it.skipIf(!process.env.OUTLOOK_CLI_E2E, 'Requires OUTLOOK_CLI_E2E=1')`. Use the test reporter to surface skip reasons.

**See:** `test/integration/` test files, `scripts/test-report.js`

---

## 53. Bridge `account list` Shows "not yet authenticated" for Bridge Accounts

**Symptoms:** Running `account list` with a bridge-provider account shows "Status: not yet authenticated" even when the bridge is running and healthy.

**Why it happens:** Account status logic checks for MSAL token cache files. Bridge accounts don't use MSAL — they authenticate via HMAC shared secret. The status check doesn't know about bridge providers.

**Fix:** For bridge-provider accounts, check bridge health endpoint instead of MSAL cache. Show bridge status (online/offline), connected email, and bridge URL.

**See:** `src/node/cli/account.js`, `src/dotnet/Accounts/AccountManager.cs`

---

## 54. PowerShell Console Encoding Garbles Vitest UTF-8 Output

**Symptoms:** Build output shows `Γ£ô` and `Γåô` instead of checkmarks (✓) and circles (○).

**Why it happens:** PowerShell's default console encoding doesn't match vitest's UTF-8 output. Windows console uses code page 437 or 1252 by default.

**Fix:** Set `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8` in build scripts, or add `$OutputEncoding = [Console]::OutputEncoding = [Text.UTF8Encoding]::new()` to PowerShell profile.

**See:** `build.ps1`, vitest output configuration

---

## 55. Integration Test Account Name Mismatch Breaks ALL E2E Tests

**Symptoms:** ALL 20+ integration test suites fail with AUTH_NO_TOKEN or "No valid token for account X".

**Why it happens:** Tests use `OUTLOOK_CLI_TEST_ACCOUNT` environment variable, but the account might be registered under a different alias. One wrong account name cascades to all suites.

**Fix:** Validate account alias exists at test suite setup (in helpers.js `assertAuthReady()`), not per-test. Fail fast with a clear message: "Account 'X' not found. Available accounts: ..."

**See:** `test/integration/helpers.js` assertAuthReady, `.env` configuration

---

## 56. Bridge Returns 0 Messages When Outlook Has 100K+ Inbox

**Symptoms:** `mail inbox` via bridge returns empty results even though Outlook has messages.

**Why it happens:** COM API's default store may not match the expected mailbox. Multi-store Outlook configurations (multiple Exchange accounts, PST files) route to the wrong store without explicit storeId mapping.

**Fix:** Configure `accounts` map in `bridge.json` with explicit storeId for each account. Use OutlookWrapper's store enumeration to find the correct store.

**See:** `src/bridge/Com/OutlookWrapper.cs`, bridge.json accounts configuration

---

## 57. build.ps1 Must Validate Published Binaries Are Current

**Symptoms:** User runs CLI after code changes, gets old behavior because binary wasn't republished.

**Why it happens:** `dotnet publish` is a manual step. Developers forget after code changes. Tests pass because they may test source directly, not the published binary.

**Fix:** build.ps1 should: (1) compare source file timestamps against published binary, (2) warn if binary is older than source, (3) optionally auto-republish. Binary parity tests in `test/dotnet/native-binary.test.js` catch some drift but not all.

**See:** `build.ps1`, `test/dotnet/native-binary.test.js`

---

## 58. Calendar Tests Fail Near Day/Week Boundaries Due to Timezone

**Symptoms:** Calendar integration tests intermittently fail when run near midnight or at week boundaries.

**Why it happens:** Events created with relative dates ("today", "this week") may land in different calendar days depending on time-of-day plus timezone offset. A test run at 11:30 PM ET creates an event that appears in "tomorrow" in UTC.

**Fix:** Use explicit ISO date ranges in tests, not relative "today"/"week" commands. Set explicit timezone with `--tz` flag in test commands.

**See:** `test/integration/calendar-read.test.js`, `test/integration/calendar-lifecycle.test.js`

---

## 59. Bridge Scripts Must Find Executable Relative to Script Location

**Symptoms:** `bridge-start.ps1` fails with "file not found" when run from a different directory than expected.

**Why it happens:** Scripts use hardcoded relative paths like `publish-bridge\outlook-bridge.exe` instead of resolving relative to the script's own location.

**Fix:** Use `$PSScriptRoot` for all path resolution: `$bridgeExe = Join-Path $PSScriptRoot "publish-bridge\outlook-bridge.exe"`. This works regardless of the caller's working directory.

**See:** `bridge-start.ps1`, `bridge-stop.ps1`, `bridge-config.ps1`

---

## 60. global.json `rollForward` Policy Breaks on SDK Major Version Upgrades

**Symptoms:** `dotnet build` fails with "A compatible .NET SDK was not found" even though a .NET SDK is clearly installed. The error shows `global.json` requesting a version that doesn't match the installed SDK.

**Why it happens:** `global.json` with `"rollForward": "latestFeature"` only rolls forward within the same major.minor version (e.g., 8.0.100 → 8.0.400). When a developer upgrades to a new major SDK version (e.g., .NET 10), the old policy refuses it. The projects target `net8.0` but the SDK version and target framework are independent — any SDK ≥ 8.0 can build `net8.0` projects.

**Fix:** Use `"rollForward": "latestMajor"` in `global.json`. This accepts any SDK version ≥ the specified minimum while the `<TargetFramework>net8.0</TargetFramework>` in each `.csproj` still controls the actual build target.

**Rule:** Never change `rollForward` back to `"latestFeature"` or `"latestPatch"`. If you need to pin to a specific SDK version for reproducible builds, do so in CI only — developer machines should always use `latestMajor`.

**See:** `global.json`, `src/dotnet/OutlookCli.csproj`, `src/bridge/Microsoft.M365Tool.Bridge.csproj`
