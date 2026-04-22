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

### Bridge-Specific Files

When modifying bridge providers or bridge server behavior, keep these files in sync:

| CLI Provider (src/dotnet/Providers/) | Bridge Server (src/bridge/) |
|---|---|
| `BridgeMailProvider.cs` — HTTP client for mail | `Program.cs` — mail API routes |
| `BridgeCalendarProvider.cs` — HTTP client for calendar | `Program.cs` — calendar API routes |
| `BridgeContactsProvider.cs` — HTTP client for contacts | `Program.cs` — contacts API routes |
| HMAC signing in each provider | `Security/BridgeSecurity.cs` — HMAC verification |

**Important:** HMAC signing logic is duplicated between CLI providers and bridge server because they are separate executables with no shared project reference. If you change the signing scheme, update both sides.

When adding a new Graph provider method (e.g., `GraphMailProvider.FlagMessageAsync`), also add the corresponding bridge method in `BridgeMailProvider` + the bridge HTTP endpoint in `Program.cs` + the COM operation in `OutlookWrapper.cs`.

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
- **If changing `--json` output format**: search `test/integration/` for references to the changed fields and update those tests too. Integration tests parse JSON from the published binary and will break on format changes.

### 5. Rebuild and Verify

```powershell
# Full verification cycle
npm test                              # Node.js tests pass
dotnet build src\dotnet               # C# builds
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
npm test                              # Binary tests pass with fresh build
```

**MANDATORY**: Tests must pass before committing. If tests fail, fix them before proceeding. Never commit with broken tests.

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
   var priorityOption = new Option<string>("--priority") { Description = "Filter by priority (low, normal, high)" };
   inboxCommand.Options.Add(priorityOption);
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

## Worked Example: Adding a New Command End-to-End

This walkthrough adds a hypothetical `mail attachments <message-id>` command that lists attachments for a given email. It touches every layer: Graph API module, CLI command, output formatting, tests, and the C# mirror.

### Node.js Side

#### 1. Create the Graph API module — `src/node/graph/attachments.js`

```javascript
// src/node/graph/attachments.js
import { buildQueryString } from './query.js';

export async function listAttachments(client, messageId, options = {}) {
    if (!messageId) {
        throw new Error('Message ID is required. Use `outlook-cli mail inbox` to find message IDs.');
    }

    const params = [];
    params.push("$select=id,name,contentType,size,isInline,lastModifiedDateTime");

    if (options.top) {
        params.push(`$top=${options.top}`);
    }

    const query = buildQueryString(params);
    const endpoint = `${client.userPath}/messages/${messageId}/attachments${query}`;
    const data = await client.get(endpoint);
    return data.value || [];
}
```

Key points:
- Named export (`export function`), no default export
- Validate `messageId` immediately with an actionable error message
- Use `client.userPath` so delegate access (`--as`) works automatically
- Limit fields with `$select` to reduce payload size

#### 2. Add the command handler in `src/node/cli/mail.js`

```javascript
// In src/node/cli/mail.js — add after existing subcommands

mail
    .command('attachments <message-id>')
    .description('List attachments for a message')
    .option('--top <n>', 'Maximum number of attachments', '25')
    .option('-o, --output <format>', 'Output format (text, json, markdown, html)', 'text')
    .option('--as <email>', 'Access a shared/delegate mailbox')
    .action(async (messageId, options) => {
        const client = await createAuthenticatedClient(options);
        const attachments = await listAttachments(client, messageId, options);
        await output('attachmentList', attachments, options);
    });
```

The command is registered as a subcommand of `mail`, so users invoke it as `outlook-cli mail attachments <id>`. No changes to `src/node/cli/index.js` are needed — `mail.js` already registers all mail subcommands.

#### 3. Add output formatting — `src/node/output/formatter.js`

```javascript
// In src/node/output/formatter.js — add alongside mailList, eventList, etc.

export function attachmentList(attachments) {
    if (!attachments || attachments.length === 0) {
        return 'No attachments found.';
    }

    const lines = [];
    const header = 'Name'.padEnd(40) + 'Size'.padStart(12) + '  Type'.padEnd(30) + '  Inline';
    lines.push(header);
    lines.push('─'.repeat(header.length));

    for (const att of attachments) {
        const name = (att.name || '(unnamed)').substring(0, 38).padEnd(40);
        const size = formatFileSize(att.size).padStart(12);
        const type = ('  ' + (att.contentType || 'unknown')).padEnd(30);
        const inline = att.isInline ? '  Yes' : '  No';
        lines.push(`${name}${size}${type}${inline}`);
    }

    return lines.join('\n');
}

function formatFileSize(bytes) {
    if (bytes == null) return '—';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}
```

Optionally add `attachmentList` to `markdown.js` and `html.js` as well. The `render.js` dispatcher will fall back to `formatter.js` (text format) if a format-specific function is not found.

#### 4. Registration in `src/node/cli/index.js`

No changes needed. Mail subcommands are registered inside `src/node/cli/mail.js` itself. The `index.js` file already imports and registers the top-level `mail` command group.

#### 5. Add tests — `test/node/graph/attachments.test.js`

```javascript
// test/node/graph/attachments.test.js
import { describe, it, expect, vi } from 'vitest';
import { listAttachments } from '../../../src/node/graph/attachments.js';

function createMockClient(responseData = { value: [] }) {
    return {
        userPath: '/me',
        get: vi.fn().mockResolvedValue(responseData),
    };
}

describe('listAttachments', () => {
    it('should call correct Graph API endpoint', async () => {
        const client = createMockClient();
        await listAttachments(client, 'AAMkADEz');
        expect(client.get).toHaveBeenCalledWith(
            expect.stringContaining('/me/messages/AAMkADEz/attachments')
        );
    });

    it('should include $select in query', async () => {
        const client = createMockClient();
        await listAttachments(client, 'AAMkADEz');
        expect(client.get).toHaveBeenCalledWith(
            expect.stringContaining('$select=id,name,contentType,size')
        );
    });

    it('should throw when messageId is missing', async () => {
        const client = createMockClient();
        await expect(listAttachments(client, '')).rejects.toThrow('Message ID is required');
    });

    it('should respect --top option', async () => {
        const client = createMockClient();
        await listAttachments(client, 'AAMkADEz', { top: 10 });
        expect(client.get).toHaveBeenCalledWith(
            expect.stringContaining('$top=10')
        );
    });

    it('should use delegate path when userPath is set', async () => {
        const client = createMockClient();
        client.userPath = '/users/shared@example.com';
        await listAttachments(client, 'AAMkADEz');
        expect(client.get).toHaveBeenCalledWith(
            expect.stringContaining('/users/shared@example.com/messages/')
        );
    });

    it('should return empty array when no attachments exist', async () => {
        const client = createMockClient({ value: [] });
        const result = await listAttachments(client, 'AAMkADEz');
        expect(result).toEqual([]);
    });
});
```

### C# Side

#### 1. Add to `src/dotnet/Graph/MailService.cs`

```csharp
// In MailService.cs — add a new static method

public static async Task<JsonElement> ListAttachmentsAsync(
    GraphClient client, string messageId, int top = 25)
{
    if (string.IsNullOrEmpty(messageId))
        throw new ArgumentException("Message ID is required. Use `outlook-cli mail inbox` to find message IDs.");

    var select = "$select=id,name,contentType,size,isInline,lastModifiedDateTime";
    var endpoint = $"{client.UserPath}/messages/{messageId}/attachments?{select}&$top={top}";
    return await client.GetAsync(endpoint);
}
```

#### 2. Add command in `src/dotnet/Program.cs`

```csharp
// In Program.cs — find the mail command group, add:

var attachmentsCommand = new Command("attachments", "List attachments for a message");
var msgIdArg = new Argument<string>("message-id", "The message ID");
var topOption = new Option<int>("--top", () => 25, "Maximum number of attachments");
attachmentsCommand.AddArgument(msgIdArg);
attachmentsCommand.AddOption(topOption);
attachmentsCommand.AddOption(outputOption);   // reuse global output option
attachmentsCommand.AddOption(asOption);       // reuse delegate access option

attachmentsCommand.SetAction(async (parseResult, cancellationToken) =>
{
    var messageId = parseResult.GetValue(msgIdArg)!;
    var top = parseResult.GetValue(topOption);
    var outputFormat = parseResult.GetValue(outputOption) ?? "text";
    var asEmail = parseResult.GetValue(asOption);

    var client = await CreateClient(parseResult, asEmail, cancellationToken);
    var result = await MailService.ListAttachmentsAsync(client, messageId, top);
    OutputFormatter.PrintAttachmentList(result, outputFormat);
});

mailCommand.AddCommand(attachmentsCommand);
```

#### 3. Register types in `OutlookCliJsonContext.cs`

If you define any new DTOs for the attachment response, register them:

```csharp
// In OutlookCliJsonContext.cs
[JsonSerializable(typeof(AttachmentResponse))]
[JsonSerializable(typeof(List<AttachmentItem>))]  // if needed
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

In practice, `ListAttachmentsAsync` returns `JsonElement` directly (matching the existing pattern in `MailService`), so no new DTOs may be needed unless you add strongly-typed models.

#### 4. Add to `src/dotnet/Output/OutputFormatter.cs`

```csharp
// In OutputFormatter.cs

public static void PrintAttachmentList(JsonElement data, string format)
{
    var attachments = data.GetProperty("value").EnumerateArray().ToList();
    if (attachments.Count == 0)
    {
        Console.WriteLine("No attachments found.");
        return;
    }

    if (format == "json")
    {
        Console.WriteLine(data.GetRawText());
        return;
    }

    Console.WriteLine($"{"Name",-40}{"Size",12}  {"Type",-28}  Inline");
    Console.WriteLine(new string('─', 86));

    foreach (var att in attachments)
    {
        var name = Truncate(att.GetPropertyOrDefault("name", "(unnamed)"), 38);
        var size = FormatFileSize(att.GetPropertyOrDefault("size", 0));
        var type = att.GetPropertyOrDefault("contentType", "unknown");
        var isInline = att.GetPropertyOrDefault("isInline", false) ? "Yes" : "No";
        Console.WriteLine($"{name,-40}{size,12}  {type,-28}  {isInline}");
    }
}
```

Column widths must match the Node.js `formatter.js` implementation exactly — the binary parity tests compare output structure.

#### 5. Republish the NativeAOT binary

```powershell
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
```

### Testing the Complete Feature

#### 1. Unit tests (already shown above)

Run during development:

```bash
npx vitest run test/node/graph/attachments.test.js
```

#### 2. Binary parity test — `test/dotnet/native-binary.test.js`

```javascript
it('should show mail attachments help', async () => {
    const { stdout, exitCode } = await run(['mail', 'attachments', '--help']);
    expect(exitCode).toBe(0);
    expect(stdout).toContain('attachments');
    expect(stdout).toContain('message-id');
    expect(stdout).toContain('--top');
});
```

#### 3. CLI integration test — `test/shared/cli.test.js`

If the command has user-visible behavior worth testing end-to-end (e.g., output structure), add a test here. For a simple list command, the unit tests and binary parity tests are usually sufficient.

#### 4. Full verification

```powershell
npm test                                   # All Node.js tests pass
dotnet build src\dotnet                    # C# builds with 0 errors
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64
npm test                                   # Binary tests pass against fresh publish
```

---

## Paired Files — Must Stay in Sync

When you modify behavior in one implementation, you **must** update the corresponding file in the other implementation. This table lists every paired file and what they share:

| Node.js File | C# File | What They Share |
|---|---|---|
| `src/node/output/formatter.js` | `src/dotnet/Output/OutputFormatter.cs` | Column widths, field selection, date formatting, table layout |
| `src/node/security/crypto.js` | `src/dotnet/Security/CryptoService.cs` | Binary format `[salt:32][iv:12][authTag:16][ciphertext]`, PBKDF2 iteration count (310,000), key derivation params |
| `src/node/security/token-validator.js` | `src/dotnet/Security/TokenValidator.cs` | Forbidden scope list, JWT parsing logic, opaque token handling |
| `src/node/graph/mail.js` | `src/dotnet/Graph/MailService.cs` | API endpoints, query parameters, OData `$select` fields |
| `src/node/graph/calendar.js` | `src/dotnet/Graph/CalendarService.cs` | Calendar view endpoints, date range handling, timezone logic |
| `src/node/graph/contacts.js` | `src/dotnet/Graph/ContactsService.cs` | People API endpoints, search behavior |
| `src/node/graph/client.js` | `src/dotnet/Graph/GraphClient.cs` | Retry logic (401 clear+retry, 429 backoff), pagination, `userPath` pattern |
| `src/node/auth/token-cache.js` | `src/dotnet/Auth/TokenCacheHelper.cs` | Cache file naming (`cache-{alias}.enc`), encryption/decryption calls |
| `src/node/accounts/manager.js` | `src/dotnet/Accounts/AccountManager.cs` | `accounts.json` schema, alias resolution, default account logic |
| `src/node/db/database.js` | `src/dotnet/Database/OperationsDb.cs` | SQLite schema (tables, columns), migration versioning |
| `src/node/config.js` | `src/dotnet/Config/ConfigManager.cs` | Config resolution order, environment variable names, defaults |
| `src/node/errors.js` | `src/dotnet/Errors/OutlookCliException.cs` | Error categories, exit codes, user-facing message format |

### The Sync Contract

When you change behavior in any paired file, you **MUST** update the corresponding file in the other implementation. This is the fundamental contract of the dual-implementation architecture.

The CI test suite catches **some** drift automatically — binary parity tests verify that both implementations accept the same command-line arguments, produce similar `--help` output, and return matching exit codes. However, **logic differences are not caught by automated tests**. For example, if you change the `$select` fields in a Graph API query in Node.js but forget to update C#, both implementations will still pass all tests independently — they'll just return different data from Microsoft Graph. Similarly, if you change column widths in `formatter.js` but not `OutputFormatter.cs`, the text output will differ between runtimes with no test failure.

The only reliable defense is discipline: every PR that touches a paired file must include changes to both sides. Code reviewers should check the paired files table above and flag any one-sided changes.

## Step-by-Step: Fixing a Bug

---

## WHY Comments Standard

### The Rule

Every non-trivial code block must explain WHY, not just WHAT. This is especially important in a dual-implementation project where design decisions affect both Node.js and C# implementations.

### Comment Formatting Standard

> **⚠️ CRITICAL: Extend comments to USE the full 100-column width. Do NOT wrap early at column 70
> or 80. Comments that wrap at 70-80 columns are incorrect and must be reflowed to ~100 columns.
> The goal is readable, full-width comments — not narrow columns with excessive line breaks.**

All comment text must wrap at **column 100**. This applies to both `//` line comments and
`/** */` block comments, across the entire project:

- **Product code** (`src/node/`, `src/dotnet/`)
- **Test files** (`test/`)
- **Markdown documentation** (`agents/`, `docs/`)
- **PowerShell scripts**

**Line-width rule**: Start counting from column 1 of the line (including leading whitespace).
The closing characters of the line must not extend past column 100. Each line should use
**approximately 95-100 columns** before wrapping — do not leave 20-30 columns of unused space.

**Before (too wide — runs past column 100):**
```javascript
// This is a really long comment that explains something important about the authentication flow and why we need to handle token refresh carefully to avoid race conditions in concurrent requests
```

**After (wrapped at ~100 columns — each line extends close to column 100):**
```javascript
// This is a really long comment that explains something important about the authentication flow
// and why we need to handle token refresh carefully to avoid race conditions in concurrent
// requests to the Graph API.
```

> **Common Mistake:** AI-generated comments often wrap at 70-80 columns. This is WRONG. When
> writing or reviewing comments, ensure each line uses approximately 95-100 columns before wrapping
> to the next line. Short lines waste vertical space and make comments harder to read.

**Block comment example (also wraps at 100 columns):**
```javascript
/**
 * WHY: The retry loop uses exponential backoff with jitter to avoid thundering-herd
 * problems when many CLI instances hit a 429 rate limit simultaneously. Without jitter,
 * all instances would retry at the same instant, causing another 429.
 */
```

**Section separators**: Use `// ──` bars (with box-drawing characters `U+2500`) to visually
separate major sections in a file. Pad to column 100:
```javascript
// ── Authentication ──────────────────────────────────────────────────────────
```

**File headers**: Every file should have a purpose block at the top:
```javascript
/**
 * PURPOSE: Brief description of what this file does and why it exists.
 * WHAT: What functionality it provides.
 * HOW-TO-DEBUG: How to diagnose issues when tests fail or behavior is wrong.
 * RELATED FILES: Other files that interact with this one.
 */
```

### Blank Line Before Comments

> **⚠️ CRITICAL: When a comment follows a line of code, there MUST be a blank line between the
> code and the comment. The pattern "code / comment / code" without a blank line is incorrect.
> Always use "code / blank line / comment / code" to visually separate logical blocks.**

This rule applies everywhere: product code, tests, scripts, and configuration files.

```javascript
// BAD — comment jammed against preceding code, hard to scan
const result = await client.get(url);
// WHY: Graph API returns 200 with empty body for deleted items
if (!result.value) return null;

// GOOD — blank line before comment creates visual separation
const result = await client.get(url);

// WHY: Graph API returns 200 with empty body for deleted items
if (!result.value) return null;
```

**Exceptions** (do NOT add a blank line):
- First line inside a block/function (comment immediately after `{`)
- Consecutive comment lines (no blank lines between related comments)
- File-level headers at the top of the file

### Comment Density

Every non-trivial code block should have a WHY comment. Comments should explain:

1. **WHY the code exists** — not WHAT it does (the code shows that)
2. **Design decisions and rejected alternatives** — future maintainers need context
3. **Edge cases and gotchas** — anything surprising or non-obvious
4. **Diagnostic guidance** — especially in tests: what a failure means and how to fix it

### What Good WHY Comments Look Like

**Gold standard reference**: `src/dotnet/AtomicFileHelper.cs` — every constant, method, and design decision has a WHY comment explaining the rationale.

Comments should answer:
1. **WHY does this code exist?** What problem does it solve?
2. **WHY this approach?** What alternatives were considered and rejected?
3. **WHY was this not obvious initially?** If a fix was needed, what was the original misunderstanding?
4. **WHY does this interact with the other runtime?** Cross-runtime parity notes.

### Examples

```csharp
// BAD — describes WHAT (obvious from the code)
// Write content to temp file
File.WriteAllText(tempFile, content);

// GOOD — explains WHY
// WHY write to temp file first: File.WriteAllText holds an exclusive lock on the
// target during the write. Concurrent readers would be blocked or see partial data.
// Writing to a temp file first ensures the target is only updated atomically.
File.WriteAllText(tempFile, content);
```

```javascript
// BAD — describes WHAT
// Check if the scope is forbidden
if (FORBIDDEN_SCOPES.includes(scope)) { ... }

// GOOD — explains WHY
// WHY this check: Mail.ReadWrite.All grants application-level access to ALL mailboxes
// in the organization — a catastrophic security risk. This defense-in-depth check runs
// on every token acquisition, not just at login, in case scopes change server-side.
if (FORBIDDEN_SCOPES.includes(scope)) { ... }
```

### When to Skip Comments

- Trivial getters/setters that are self-explanatory
- Standard language patterns (null checks, for loops)
- Code that is literally described by its function/variable name

### Test Files — Extra Requirements

Test files need MORE commenting than production code, not less. A failing test is the most
common entry point for a developer who didn't write the code. Comments are **not optional** —
every test must have a WHY comment (a good test name alone is not sufficient). Every test
file must include:

1. **File-level header**: PURPOSE, WHAT'S TESTED, HOW TO DEBUG, RELATED FILES
2. **Section separators**: `// ── SECTION NAME ──────` between logical groups
3. **Per-test WHY**: What regression does this test catch? What does failure mean?
4. **Diagnostic guidance**: "If this fails, check X first" — specific to each test
5. **100-column wrapping**: All comments wrap at column 100 (see §Comment Formatting Standard)

See TESTING.md "Test Comment Requirements" for the full standard and `test/node/output/reply-extract.test.js` for a gold-standard example.

---

## Test Commenting Standard

### The Rule

Every test must be self-documenting. If a test fails in CI, the developer looking at the failure should understand:
1. **WHAT** is being tested (describe block comment)
2. **WHY** this test exists — what bug or requirement it validates (it block comment or inline)
3. **HOW** to debug if it fails (expected vs actual, common causes)

### What Good Test Comments Look Like

```javascript
/**
 * Tests the HMAC-SHA256 authentication flow between CLI and bridge.
 * WHY: Bridge security is the trust boundary between untrusted CLI
 * and trusted Outlook COM access. HMAC verification must reject
 * expired timestamps, replayed nonces, and tampered signatures.
 * See: agents/ARCHITECTURE.md §Request Flow — COM Bridge
 */
describe('Bridge HMAC Security', () => {
    // WHY: Timestamps older than 60s indicate replay attacks or clock skew.
    // The 60s window balances security (tighter = harder to replay) against
    // operational reality (NTP skew, slow networks).
    it('should reject requests with expired timestamps', () => {
        // ...
    });
});
```

### When to Comment Tests

- **Always**: describe() block — explain what subsystem is being tested and why
- **Always**: it() block for non-obvious tests — explain what regression or bug this catches
- **Skip if obvious**: Simple validation tests like "should return null for empty input"
- **Always**: Skip reasons — `it.skip('Requires OUTLOOK_CLI_E2E=1 — see TESTING.md §Integration')`

---

## Atomic File I/O for Shared State

### The Problem

Both Node.js and C# read/write shared state files in `~/.outlook-cli/`. On Windows, file handles linger after process exit, causing:
- **Write corruption**: Readers see partial files during non-atomic writes
- **File locking**: Readers with default `FileShare.Read` block writers doing `File.Replace`

### The Rule

**Node.js**: Use `writeFileSync(tmpFile, data)` + `renameSync(tmpFile, targetFile)` for all shared state writes. See `src/node/auth/token-cache.js:101-106`.

**C#**: Use `AtomicFileHelper.WriteAllTextAtomic()` or `WriteAllBytesAtomicAsync()` for writes, and `ReadAllTextSafe()` or `ReadAllBytesSafeAsync()` for reads. Never use `File.WriteAllText` or `File.ReadAllText` for shared state files.

### Shared State Files (both runtimes must use atomic I/O)

| File | Updated By | Sensitivity |
|------|-----------|-------------|
| `cache-{alias}.enc` | Token acquisition (every command) | **CRITICAL** — corruption causes auth cascade failure |
| `last-results.json` | Every mail list/search command | HIGH — corruption breaks short IDs |
| `accounts.json` | Account add/remove/set-default | MEDIUM — corruption loses account config |
| `aliases.json` | Alias set/remove | MEDIUM — corruption loses aliases |
| `page-state.json` | Every paginated command | LOW — corruption just resets pagination |
| `delta-{alias}.json` | Every watch poll cycle | LOW — corruption causes full re-sync |
| `.last-version.json` | Every CLI invocation | LOW — corruption causes false version warning |

### Cross-Runtime Compatibility

Both implementations must produce identical file formats. The encrypted cache format is:
```
[salt:32 bytes] [iv:12 bytes] [authTag:16 bytes] [ciphertext:variable]
```

Key derivation uses PBKDF2-SHA512 with 310,000 iterations (OWASP 2023 recommendation). A cache encrypted by Node.js decrypts in C# and vice versa.

1. **Reproduce** — Write a failing test that demonstrates the bug. This is the most important step — if you can't reproduce it in a test, you may not understand the root cause.
2. **Fix in Node.js** — Make the test pass. Node.js is the reference implementation; fix it there first.
3. **Check if C# has the same bug** — It almost always does. Both implementations share the same architecture, so architectural bugs (wrong API endpoint, incorrect error handling, missing retry logic) appear in both.
4. **Fix in C#** — Mirror the fix. The C# fix may look different syntactically but should address the same root cause.
5. **Rebuild NativeAOT** — The binary test suite runs against the published binary, not `dotnet run`. If you skip this step, your fix isn't tested in the production binary.
6. **Run all tests** — `npm test` twice (before and after C# rebuild) to catch regressions.

## Before You Commit — Checklist

Use this checklist for every commit that changes behavior:

```
□ All npm test pass (~1277 tests)
□ If C# changed: dotnet build succeeds (CLI and bridge)
□ If C# changed: NativeAOT CLI binary republished
□ If bridge changed: COM Bridge binary republished (stop bridge first!)
□ If C# changed: npm test passes AGAIN with fresh binary
□ Published binaries verified with --version or --help
□ New behavior has tests (both unit and binary if applicable)
□ Error messages are actionable ("Run `outlook-cli X` to fix" not just "Error")
□ No secrets, tokens, or personal data in code or test fixtures
□ If adding new JSON types in C#: registered in OutlookCliJsonContext.cs
□ If changing file formats: both implementations read/write the same format
□ If changing CLI options: both implementations accept the same flags
□ Documentation updated if user-facing behavior changed
```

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
- **System.CommandLine at stable 2.0.5** — see `agents/BUILDING.md` for the API reference and `agents/COMMON-PITFALLS.md` §19 for migration notes
- **`Dns.GetHostName()`** for hostname (not `Environment.MachineName` which uppercases on Windows — breaks crypto interop)

## Security Constraints — CRITICAL

- **`Mail.ReadWrite.All` is FORBIDDEN** — application-level access to all mailboxes is never allowed
- **`Mail.Send` and `Mail.Send.Shared` are both ALLOWED** — individual send permissions are fine
- **Token validation runs on every request** — this is defense-in-depth, never bypass it
- **Never log or display tokens** — not even in verbose mode
- **AES-256-GCM IV must be 12 bytes** (not 16) for .NET AesGcm compatibility

### Security Review Checklist

Before any PR that touches security-sensitive code, verify:

- [ ] **New MSAL scopes**: Document re-auth requirement. Users must run `auth login` again after scope changes (→ COMMON-PITFALLS.md §43)
- [ ] **New Graph API endpoints**: Verify `userPath` is prepended for delegate access support
- [ ] **File I/O on shared state**: Uses AtomicFileHelper (C#) or temp+rename (Node.js) — never direct writes (→ COMMON-PITFALLS.md §26)
- [ ] **Bridge changes**: HMAC auth still works, read-only mode enforced, send controls respected
- [ ] **Error messages**: No tokens, credentials, or internal paths exposed. Check both runtimes
- [ ] **Token validation**: `validateTokenScopes()` / `TokenValidator` still runs on every acquisition
- [ ] **Crypto changes**: IV is 12 bytes, PBKDF2 iterations unchanged, hostname normalized to lowercase

## Before-You-Commit Checklist

Run through this checklist before pushing any change. Not every item applies to every PR — check the ones relevant to your change.

```
- [ ] All `npm test` tests pass (~1277 tests)
- [ ] If Node.js code changed: relevant unit tests added/updated in `test/node/`
- [ ] If C# code changed: `dotnet build src\dotnet` succeeds with 0 errors
- [ ] If C# code changed: NativeAOT binary republished (`dotnet publish ... -o publish\win-x64`)
- [ ] If bridge changed: bridge binary republished (`dotnet publish src\bridge -c Release -r win-x64 -o publish-bridge`)
- [ ] If bridge changed: stop running bridge FIRST (`.\bridge-stop.ps1`) — file locks prevent overwrite
- [ ] If C# code changed: `npm test` passes again (binary tests run against fresh publish)
- [ ] Published binaries verified (`publish\win-x64\outlook-cli.exe --version`)
- [ ] If new type added in C#: registered in `OutlookCliJsonContext.cs`
- [ ] If CLI interface changed: both Node.js and C# implementations updated
- [ ] If CLI interface changed: `test/shared/cli.test.js` updated
- [ ] If CLI interface changed: `test/dotnet/native-binary.test.js` updated
- [ ] If output format changed: `formatter.js` and `OutputFormatter.cs` both updated
- [ ] If error messages changed: same message in both runtimes
- [ ] If file format changed (accounts.json, etc.): both runtimes read/write the new format
- [ ] If crypto or auth changed: real-world validation performed (see REAL-WORLD-VALIDATION.md)
- [ ] If security-sensitive: token-validator.js and TokenValidator.cs both updated
- [ ] No secrets, tokens, or credentials in code or comments
- [ ] Test names start with "should"
- [ ] Temp directories cleaned up in afterEach
- [ ] No `export default` in Node.js modules
- [ ] All imports use `.js` extensions
```

## Documentation Update Rule — MANDATORY

When any command, option, flag, or output format changes, the corresponding documentation in `docs/usage/` **must** be updated in the same commit. The per-command reference files are the user-facing truth:

| Changed | Update |
|---|---|
| New command or subcommand | Add to the relevant `docs/usage/*.md` file |
| New option on existing command | Add to the option table with description, default, and example |
| Changed option name (e.g., `--tz` → `--timezone`) | Update all references in docs |
| Changed output format | Update example output in docs |
| Changed error messages | Update troubleshooting tables |
| New feature (watch mode, etc.) | Add detailed section with examples |

**Users copy/paste from these docs.** If the docs say `--reply-all` but the CLI actually uses `--all`, users get errors and lose trust. Every example must actually work when pasted into a terminal.

The per-command files in `docs/usage/` are:
- `README.md` — Global options, short IDs, output formats
- `mail.md` — All mail subcommands
- `calendar.md` — All calendar subcommands
- `contacts.md` — Contacts search + alias management
- `auth.md` — Login/logout/status
- `account.md` — Account management
- `watch.md` — Watch modes and options
- `diagnostics.md` — Doctor, log, upgrade, telemetry

## Skill Integration Maintenance

When modifying the CLI, keep the skill integrations in sync.

### Checklist for New CLI Commands or Options

1. **Update both SKILL.md files** (`skill/openclaw/SKILL.md` and `skill/nanoclaw/SKILL.md`)
   - Add the new command to the appropriate section (Email Read, Email Write, Calendar, OneDrive, etc.)
   - Include the `--json --yes` flags in all examples
   - If the command has a `--redact` option, document it

2. **Update workflow patterns** if the new command enables new multi-step workflows

3. **Run skill tests** — `npx vitest run test/node/skill/` verifies:
   - Every CLI command is documented in both SKILL.md files
   - YAML frontmatter is valid and complete
   - Gateway scripts are syntactically correct

4. **Update user guides** if the change affects setup or configuration:
   - `docs/guides/openclaw-setup.md`
   - `docs/guides/nanoclaw-setup.md`

### Checklist for Gateway Script Changes

1. JSONL output goes to **stdout only** — status messages to stderr
2. Test both webhook and fast-poll modes
3. Ensure `--no-calendar` flag works correctly
4. Update both `.ps1` and `.sh` variants

### Checklist for New Scopes

Adding a new Microsoft Graph scope (e.g., Files.ReadWrite):
1. Update `src/node/auth/msal-client.js` scope lists
2. Update `src/dotnet/Auth/MsalClientFactory.cs` scope lists
3. **Users must re-run `auth login`** after scope changes — document this
4. Update SKILL.md files if the scope enables new commands
5. Update `docs/guides/` Azure AD app permission sections
