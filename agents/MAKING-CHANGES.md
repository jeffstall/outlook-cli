# Making Changes — outlook-cli

## The Dual-Implementation Rule

This project has two complete implementations: Node.js (`src/node/`) and C# (`src/dotnet/`). **They must stay in sync.** Any behavioral change to one must be mirrored in the other. This includes:

- Command-line options and arguments
- Output format and content
- Error messages and exit codes
- File format changes (accounts.json, aliases.json, delta tokens, encrypted caches)
- New features (commands, flags, modes)

The only exceptions are implementation-specific internals (e.g., Node.js ESM module patterns vs C# class structure) and features explicitly marked as single-runtime (e.g., webhook mode is Node.js only; the C# version shows a redirect message).

## Step-by-Step: Adding a Feature

### 1. Plan the Change

Before coding, understand what files need to change in both implementations:

| Node.js | C# Equivalent |
|---|---|
| `src/node/cli/{command}.js` | `src/dotnet/Program.cs` (same file, find the command section) |
| `src/node/graph/mail.js` | `src/dotnet/Graph/MailService.cs` |
| `src/node/graph/calendar.js` | `src/dotnet/Graph/CalendarService.cs` |
| `src/node/graph/client.js` | `src/dotnet/Graph/GraphClient.cs` |
| `src/node/auth/msal-client.js` | `src/dotnet/Auth/MsalClientFactory.cs` |
| `src/node/auth/token-cache.js` | `src/dotnet/Auth/TokenCacheHelper.cs` |
| `src/node/security/crypto.js` | `src/dotnet/Security/CryptoService.cs` |
| `src/node/security/token-validator.js` | `src/dotnet/Security/TokenValidator.cs` |
| `src/node/accounts/manager.js` | `src/dotnet/Accounts/AccountManager.cs` |
| `src/node/output/render.js` + `formatter.js` | `src/dotnet/Output/OutputFormatter.cs` |
| `src/node/errors.js` | `src/dotnet/Errors/OutlookCliException.cs` |
| `src/node/config.js` | `src/dotnet/Config/ConfigManager.cs` |
| `src/node/watch/watcher.js` | `src/dotnet/Program.cs` (watch command section) |

### 2. Implement in Node.js First

Node.js is the reference implementation. Implement and test there first:

```bash
# Edit files in src/node/
# Write tests in test/node/

# Run affected tests during development
npx vitest run test/node/graph/client.test.js

# Run all tests before moving to C#
npm test
```

### 3. Mirror in C#

Port the logic to C#. Key differences to account for:

#### Module Patterns

```javascript
// Node.js — named exports, factory functions
export function createGraphClient(options) { ... }
export async function listMessages(client, folder, options) { ... }
```

```csharp
// C# — static service classes, async Task
public static class MailService {
    public static async Task<JsonElement> ListMessagesAsync(GraphClient client, string folder, ...) { ... }
}
```

#### JSON Serialization

Node.js uses `JSON.stringify()` / `JSON.parse()` freely. C# must use source-generated serialization:

```csharp
// Always use the context:
JsonSerializer.Serialize(value, OutlookCliJsonContext.Default.MyType);
JsonSerializer.Deserialize<MyType>(json, OutlookCliJsonContext.Default.MyType);

// If you add a new type, register it:
[JsonSerializable(typeof(MyNewType))]
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

**Never** use `JsonSerializer.Serialize(value)` without a context — it silently works in debug builds but crashes in NativeAOT.

#### Error Handling

```javascript
// Node.js
throw new GraphApiError(`Not found: ${id}`, { statusCode: 404, graphCode: 'ErrorItemNotFound' });
```

```csharp
// C#
throw new GraphApiException($"Not found: {id}", 404, "ErrorItemNotFound", "Check the message ID and try again");
```

#### HTTP Requests

```javascript
// Node.js — GraphClient wraps fetch()
const data = await client.get(`${client.userPath}/messages/${id}`);
```

```csharp
// C# — GraphClient wraps HttpClient
var data = await client.GetAsync($"{client.UserPath}/messages/{id}");
```

### 4. Add Tests

- Add unit tests in `test/node/` for the Node.js implementation
- If adding a new command or option, add a binary test case in `test/dotnet/native-binary.test.js`
- If changing CLI interface, update `test/shared/cli.test.js`

### 5. Rebuild and Verify

```powershell
# Full verification cycle
npm test                              # Node.js tests pass
dotnet build src\dotnet               # C# builds
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
npm test                              # Binary tests pass with fresh build
```

## Step-by-Step: Adding a CLI Option

Example: adding `--priority` flag to `mail inbox`.

### Node.js Side

1. **Define the option** in `src/node/cli/mail.js`:
   ```javascript
   .option('--priority <level>', 'Filter by priority (low, normal, high)')
   ```

2. **Pass it through** the command handler to the Graph API module:
   ```javascript
   const messages = await listMessages(client, folder, { ...options, priority: options.priority });
   ```

3. **Use it** in `src/node/graph/mail.js`:
   ```javascript
   if (options.priority) {
       params.push(`$filter=importance eq '${options.priority}'`);
   }
   ```

### C# Side

1. **Define the option** in `src/dotnet/Program.cs` (find the `mail inbox` command section):
   ```csharp
   var priorityOption = new Option<string>("--priority", "Filter by priority (low, normal, high)");
   inboxCommand.AddOption(priorityOption);
   ```

2. **Use it** in the command handler and pass to `MailService`.

3. **If a new DTO is needed**, register it in `OutlookCliJsonContext.cs`.

### Tests

1. **Node.js test** in `test/node/graph/mail.test.js`:
   ```javascript
   it('should filter by priority when --priority is specified', async () => {
       const client = createMockClient();
       await listMessages(client, 'Inbox', { priority: 'high' });
       expect(client.get).toHaveBeenCalledWith(expect.stringContaining("importance eq 'high'"));
   });
   ```

2. **Binary test** in `test/dotnet/native-binary.test.js`:
   ```javascript
   it('should show --priority option in mail inbox help', async () => {
       const { stdout } = await run(['mail', 'inbox', '--help']);
       expect(stdout).toContain('--priority');
   });
   ```

## Step-by-Step: Fixing a Bug

1. **Reproduce** — Write a failing test that demonstrates the bug
2. **Fix in Node.js** — Make the test pass
3. **Check if C# has the same bug** — It usually does
4. **Fix in C#** — Mirror the fix
5. **Rebuild NativeAOT** — The binary test suite runs against the published binary
6. **Run all tests** — Ensure no regressions

## Error Handling Conventions

### Node.js

```javascript
import { NetworkError, GraphApiError, AuthError } from '../errors.js';

// Network errors (DNS, connection, timeout)
throw new NetworkError('DNS resolution failed for graph.microsoft.com', {
    code: 'ENOTFOUND',
    hostname: 'graph.microsoft.com'
});

// Graph API errors (4xx, 5xx)
throw GraphApiError.fromResponse(response, body);

// Auth errors
throw new AuthError('Token expired', {
    suggestedAction: 'Run `outlook-cli auth login` to re-authenticate'
});

// Validation errors — throw immediately with actionable message
if (!messageId) {
    throw new Error('Message ID is required. Use `outlook-cli mail inbox` to find message IDs.');
}
```

### C#

```csharp
// Network errors
catch (HttpRequestException ex) {
    Console.Error.WriteLine($"❌ Network error: {ex.Message}");
    Console.Error.WriteLine("   Check your internet connection and try again.");
    return 1;
}

// Auth errors
catch (MsalUiRequiredException) {
    Console.Error.WriteLine("❌ Authentication expired.");
    Console.Error.WriteLine($"   Fix: Run `outlook-cli auth login --account {account}` to re-authenticate.");
    return 1;
}
```

### Key Principles

- **Throw immediately** for validation errors — don't let invalid state propagate
- **Actionable messages** — always tell the user what to do next
- **Network retry**: 401 → clear cache + retry once; 429 → wait Retry-After; 5xx → throw
- **Decryption failures** → warn and start fresh (user re-authenticates)
- **Never swallow errors silently** — if you catch, either handle meaningfully or rethrow

## Node.js Module Conventions

- **ESM only** (`"type": "module"` in package.json)
- **File extensions required** in imports: `import { foo } from './bar.js'` (not `'./bar'`)
- **Named exports only** — never use `export default`
- **Factory functions** for stateful objects: `createGraphClient()`, not `new GraphClient()`
- **Singleton with reset** for global state: `getAccountManager()` / `resetAccountManager()`

## C# Conventions

- **All JSON types** registered in `OutlookCliJsonContext.cs`
- **GraphClient accepts `string? bodyJson`** (pre-serialized JSON, avoids reflection)
- **Use `JsonObject`/`JsonArray`** from `System.Text.Json.Nodes` for building request bodies
- **System.CommandLine stays at beta4** — do not upgrade
- **`Dns.GetHostName()`** for hostname (not `Environment.MachineName` which uppercases on Windows — breaks crypto interop)

## Security Constraints — CRITICAL

- **`Mail.ReadWrite.All` is FORBIDDEN** — application-level access to all mailboxes is never allowed
- **`Mail.Send` and `Mail.Send.Shared` are both ALLOWED** — individual send permissions are fine
- **Token validation runs on every request** — this is defense-in-depth, never bypass it
- **Never log or display tokens** — not even in verbose mode
- **AES-256-GCM IV must be 12 bytes** (not 16) for .NET AesGcm compatibility
