# Common Pitfalls — outlook-cli

**Read this before making changes.** These are mistakes that have caused real bugs, wasted hours of debugging, and required rollbacks. Every item here comes from actual experience.

---

## 1. Forgetting to Republish the NativeAOT Binary

**The #1 most common mistake.**

After changing any file in `src/dotnet/`, you must republish:

```powershell
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
```

The test suite at `test/dotnet/native-binary.test.js` runs against `publish/win-x64/outlook-cli.exe`. If you forget to republish, you're testing old code and your changes appear to work — but they don't ship.

**Rule**: After any C# change, always: build → publish → test.

---

## 2. Using 16-byte IV Instead of 12-byte for AES-GCM

.NET's `AesGcm` requires **exactly 12-byte** IVs. Node.js `crypto.createCipheriv` accepts 16 bytes but .NET will throw `ArgumentException`. The encrypted binary format is:

```
[salt:32 bytes] [iv:12 bytes] [authTag:16 bytes] [ciphertext:variable]
```

If you change anything in crypto, verify cross-runtime decryption works.

---

## 3. Using `Environment.MachineName` in C#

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
