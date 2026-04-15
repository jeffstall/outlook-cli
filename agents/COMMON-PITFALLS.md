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

## 12. Upgrading System.CommandLine Past beta4

The C# project pins `System.CommandLine` at `2.0.0-beta4`. Later betas and the stable release changed the API significantly. Do not upgrade without a complete rewrite of the command registration in Program.cs.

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
