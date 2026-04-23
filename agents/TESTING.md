# Testing — outlook-cli

## Test Framework

**Vitest 4.x** with Jest-compatible API. Config in `vitest.config.js` (JSON reporter for test dashboard). The project is ESM (`"type": "module"`).

```bash
npm test                                          # Run all tests (unit only)
npm run test:verbose                              # With detailed reporter
npx vitest run test/unit/graph/mail.test.js       # Single file
npx vitest run -t "should handle network"         # Pattern match
npx vitest run test/unit/graph/                   # All in directory
npm run test:watch                                # Watch mode (re-runs on save)
npm run test:coverage                             # Coverage report
npm run test:report                               # Run tests + generate dashboard report
npm run test:report:json                          # Dashboard report in JSON format
npm run test:report:markdown                      # Dashboard report in markdown (for PRs)
npm run test:ci                                   # CI mode: tests + JSON report
```

## Test Reporting Dashboard

After running `npm run test:report`, a dashboard is generated showing:
- **Summary**: total/passed/failed/skipped, overall duration
- **Per-file breakdown**: test count, pass/fail, duration per file
- **Top 10 slowest tests**: helps identify Graph API bottlenecks
- **Category counts**: unit vs integration vs stress/soak/performance
- **Failure details**: full error messages for failed tests

The report generator is at `scripts/test-report.js`. Raw JSON data is written to `test-results/vitest-report.json`.

## Test Fixtures

Realistic email bodies for testing are in `test/fixtures/email-bodies/`:
- `newsletter.html` — marketing email with images, tables, CSS
- `corporate-reply.html` — Outlook reply chain with MsoNormal classes
- `invoice.html` — structured HTML with tables, addresses, payment details
- `plain-text.txt` — professional multi-paragraph email
- `unicode-intl.txt` — Japanese, Chinese, French, Arabic, emoji

## Test Organization

```
test/unit/           → Unit tests for Node.js modules (mirrors src/node/ structure)
test/integration/    → Real API tests against a live Microsoft Graph account
                       Gated behind OUTLOOK_CLI_E2E=1 environment variable
test/shared/         → CLI integration tests (work with either runtime, offline)
test/stress/         → Scale, performance, integrity, soak tests
```

### Integration tests (test/integration/)

Integration tests run against a real Microsoft Graph account and validate
end-to-end behavior that unit tests cannot catch (auth flows, eventual
consistency, JSON shape differences between runtimes). Each test file has a
comprehensive JSDoc header explaining:

- **WHAT** it tests (commands, API endpoints, scenarios)
- **WHY** it exists (what bugs/regressions it catches)
- **HOW** to debug failures (common causes, manual reproduction steps)
- **CROSS-RUNTIME** notes (JSON shape differences between Node.js and C#)
- **Graph API citations** (links to relevant Microsoft documentation)

**Running integration tests:**

```bash
# Prerequisites
export OUTLOOK_CLI_E2E=1
export OUTLOOK_CLI_TEST_ACCOUNT=ac-jstall-ms

# Run all integration tests (one file at a time to avoid rate limits)
for f in test/integration/*.test.js; do npx vitest run "$f"; done

# Run against C# binary instead of Node.js
export OUTLOOK_CLI_BIN="publish/win-x64/outlook-cli.exe"
for f in test/integration/*.test.js; do npx vitest run "$f"; done

# Run a single test file
npx vitest run test/integration/mail-read.test.js
```

**Integration test files and what they cover:**

| File | Tests | What it covers |
|------|-------|----------------|
| `account-local.test.js` | 7 | Local commands: account list, auth status, log, doctor |
| `mail-read.test.js` | 11 | Inbox listing, message read, search, folder listing |
| `mail-lifecycle.test.js` | 10 | Full lifecycle: draft→send→read→flag→mark-read→move→search→delete |
| `mail-send.test.js` | 6 | Draft creation, send, double-send error |
| `mail-draft-options.test.js` | 8 | CC, BCC, importance, HTML body, body-file, auto-detection |
| `mail-reply-forward.test.js` | 5 | Reply/forward drafts, subject prefixes, "me" resolution |
| `mail-move-delete.test.js` | 5 | Move to folder, soft-delete, ID-change-on-move |
| `mail-errors.test.js` | 6 | Error handling for invalid IDs and missing args |
| `error-messages.test.js` | 5 | Cross-command error quality, stack trace suppression |
| `short-ids.test.js` | 5 | Short ID cache population, overwrite, resolution, range errors |
| `calendar-read.test.js` | 8 | Today/week/range views, timezone, list-calendars |
| `calendar-lifecycle.test.js` | 8 | Create→view→today-check→delete, location, body |
| `contacts.test.js` | 7 | Contact search, alias CRUD lifecycle |
| `output-formats.test.js` | 6 | JSON/markdown/HTML formats, file output |
| `account-readonly.test.js` | 11 | Read-only account: add, list, write guard (all write commands blocked), mode change |

### Intentionally Skipped Tests

Some test files or individual tests are intentionally skipped under specific conditions. This
is **not** a bug — each skip has a documented reason:

| Test File | Skip Condition | Reason |
|-----------|---------------|--------|
| `cross-runtime-parity.test.js` | `OUTLOOK_CLI_E2E_PARITY=1` not set | Requires both Node.js and C# binaries built. Set `OUTLOOK_CLI_E2E_PARITY=1` to enable. |
| `telemetry-validation.test.js` | `OUTLOOK_CLI_BIN` is set (dotnet) | Telemetry is Node.js-only; C# runtime doesn't implement telemetry commands. |
| `mail-read.test.js` (some tests) | Inbox is empty | Gracefully skips message-detail tests when no messages exist. Not a failure. |
| `output-format-structure.test.js` | Inbox is empty | Skips format validation when no messages available to format. |
| Stress tests (`test/stress/`) | `@stress`/`@perf`/`@soak` tags not enabled | Stress tests are opt-in; they run long and hit real APIs hard. |

### Exchange Auto-Processing Resilience

**Problem**: Exchange silently auto-processes self-sent messages (spam filter, dedup, rules,
auto-organize). This causes 404 "Resource not found" errors that are NOT code bugs — the
message ID became invalid between when we discovered it and when we operated on it.

**Solution**: Use `refreshMessageId(currentId, subject)` from `helpers.js` before any mutating
operation (flag, mark-read, move, delete) on a message that was found by search. The helper:
1. Validates the message still exists at the given ID (`mail read` with retry404)
2. If 404, re-searches by subject to find the new ID
3. Returns null if the message is truly gone

**Pattern** (used in `mail-lifecycle.test.js`):
```javascript
import { refreshMessageId } from './helpers.js';

// Before each mutating operation, validate the ID is still valid
receivedId = await refreshMessageId(receivedId, subject) ?? receivedId;
const result = await runCliJson(['mail', 'flag', receivedId]);
```

**When to use `withFreshMessage` instead**: When the test doesn't care about a specific message
and just needs *any* accessible test message. See `mail-move-delete.test.js` for the pattern.

## Writing Tests

### Basic Structure

```javascript
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

describe('ModuleName', () => {
    it('should do the expected thing', () => {
        // arrange, act, assert
    });

    it('should handle edge case', () => {
        // ...
    });
});
```

**Naming convention**: `should <expected behavior>` — always start test names with "should".

### Test Quality Requirements

Tests must not take shortcuts that give false confidence:

- **HTML format tests**: Don't just check for `<` or `contains('<')`. Verify specific HTML structure: tag names, attributes, CSS classes. Real HTML rendering bugs produce valid HTML with wrong content
- **Markdown format tests**: Don't just check for `|` (pipe character). Verify column headers, row counts, alignment. A markdown table with wrong columns still contains `|`
- **JSON format tests**: Don't just check `JSON.parse()` succeeds. Verify specific fields, types, and values. A valid JSON response with wrong data passes parse checks
- **Error message tests**: Verify the full user-facing message, not just that an error was thrown. The error type matters less than the actionable message shown to the user

**The standard**: Every assertion should fail if the behavior it tests is broken, AND pass only when the behavior is correct. If your assertion passes for both correct and incorrect output, it's not testing anything.

### Test Comment Requirements

Every test file must be self-documenting — a developer encountering a failing test for the
first time should be able to diagnose and fix it without reading any other file. This applies
to ALL tests (unit, integration, stress, skill validation), not just integration tests.

**Comments are NOT optional.** Every test MUST have a WHY comment explaining what it validates
and what a failure means. A good test name is necessary but not sufficient — the WHY comment
provides context that names cannot (e.g., rejected alternatives, historical bugs, edge cases).

**100-column rule**: All comment text (both `//` and `/** */`) MUST extend to approximately
column 100 before wrapping. Do NOT wrap early at 70-80 columns — this is the most common
formatting mistake. Each line should use ~95-100 columns of width. See MAKING-CHANGES.md
§Comment Formatting Standard for examples and details.

**File-level header** (required for every test file):
```javascript
/**
 * PURPOSE: What this test file validates and why it exists
 * WHAT'S TESTED: Bullet list of test categories
 * HOW TO DEBUG: Step-by-step guide for diagnosing failures
 * RELATED FILES: Source files under test, paired files in other runtime
 */
```

**Section separators** (required between logical groups):
```javascript
// ── SECTION NAME ────────────────────────────────────────────────────
// Brief explanation of what this group tests and WHY it matters.
```

**Per-test comments** (required for non-obvious tests):
- **WHY this test exists**: What bug/regression does it catch?
- **What failure means**: "If this fails, you probably..." with a specific diagnosis
- **Key assertions explained**: When an assertion isn't self-evident, explain what it verifies and what a failure indicates

**What NOT to comment**:
- Obvious assertions like `expect(result).toBe(true)` after a clearly-named test
- Standard test boilerplate (imports, describe blocks)
- Tests where the test name fully explains everything

**Gold standard examples**: See the annotated test examples in the "Annotated Test Examples" section below. Also see `test/node/output/reply-extract.test.js` and `test/node/skill/skill-validation.test.js` for real-world examples of well-commented tests.

### Mocking External Dependencies

Tests are **fully offline** — no network calls, no real Microsoft auth. Mock everything external:

```javascript
// Mock an entire module (call BEFORE importing the module under test)
vi.mock('../../../src/node/auth/msal-client.js', () => ({
    createMsalClient: vi.fn(),
    acquireTokenSilently: vi.fn(),
}));

vi.mock('../../../src/node/security/token-validator.js', () => ({
    validateTokenScopes: vi.fn(),
}));

// Stub global fetch
const mockFetch = vi.fn();
vi.stubGlobal('fetch', mockFetch);

// Import AFTER mocking
const { createGraphClient } = await import('../../../src/node/graph/client.js');
```

**Important**: `vi.mock()` calls are hoisted by vitest, but the mocked module path must be relative to the test file. Dynamic imports (`await import()`) happen after mocks are set up.

### Mock Client Pattern

Many Graph API tests need a mock GraphClient. Use a helper:

```javascript
function createMockClient(overrides = {}) {
    return {
        userPath: '/me',
        get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
        post: vi.fn().mockResolvedValue(overrides.post ?? {}),
        patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
        delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
    };
}
```

### Mock HTTP Responses

```javascript
function makeJsonResponse(data, status = 200) {
    return {
        ok: status >= 200 && status < 300,
        status,
        headers: new Map([['content-type', 'application/json']]),
        json: async () => data,
        text: async () => JSON.stringify(data),
    };
}

// Usage
mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [] }));
```

### Fake JWT Tokens

For testing token validation without real Microsoft tokens:

```javascript
function createFakeJwt(payload) {
    const header = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT' })).toString('base64url');
    const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
    return `${header}.${body}.fake-signature`;
}

// Work/school account token (JWT with scp claim)
const workToken = createFakeJwt({ sub: '123', scp: 'Mail.Read Mail.Send' });

// Personal account — returns opaque token (not JWT)
const personalToken = 'EwB4A8l6BAAURSN...opaque';
```

### MSAL Token Result

The `acquireTokenSilently()` function returns `{ result, reason }`:

```javascript
// Successful token acquisition
acquireTokenSilently.mockResolvedValue({
    result: {
        accessToken: 'mock-token',
        scopes: ['Mail.Read', 'Mail.Send'],
        expiresOn: new Date(Date.now() + 3600000),
        account: { homeAccountId: 'test-id', username: 'user@example.com' },
    },
    reason: null,
});

// Failed — needs re-login
acquireTokenSilently.mockResolvedValue({
    result: null,
    reason: 'interaction_required',
});
```

### Temp Directories

Tests that write to disk must create unique directories and clean up:

```javascript
import { tmpdir } from 'node:os';
import { mkdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';

const testDir = join(tmpdir(), `outlook-cli-test-${Date.now()}-${Math.random().toString(36).slice(2)}`);

beforeEach(() => {
    mkdirSync(testDir, { recursive: true });
});

afterEach(() => {
    rmSync(testDir, { recursive: true, force: true });
});
```

### Crypto Tests (Real Encryption)

Crypto tests use **real encryption**, not mocks. This is intentional — it catches interoperability bugs:

```javascript
import { encrypt, decrypt } from '../../../src/node/security/crypto.js';

it('should encrypt and decrypt roundtrip', () => {
    const plaintext = 'Hello, secret!';
    const encrypted = encrypt(plaintext, 'test-passphrase');
    const decrypted = decrypt(encrypted, 'test-passphrase');
    expect(decrypted).toBe(plaintext);
});

it('should produce different ciphertext each time (random IV/salt)', () => {
    const encrypted1 = encrypt('same', 'pass');
    const encrypted2 = encrypt('same', 'pass');
    expect(encrypted1.equals(encrypted2)).toBe(false);
});
```

**Warning**: Each crypto test takes ~300ms due to PBKDF2 with 310K iterations. This is expected.

## Annotated Test Examples

Three complete, heavily commented test files that demonstrate outlook-cli testing patterns from simple unit tests to stress tests.

### Example 1: Unit Test with vi.mock() — Testing `listMessages`

This tests `listMessages` from `src/node/graph/mail.js`. It mocks the GraphClient and verifies that the function constructs the correct Microsoft Graph API URLs.

```javascript
// test/node/graph/mail-list.test.js
//
// PURPOSE: Verify that listMessages() builds the correct Graph API URL,
//          passes the right OData query parameters, and returns the
//          response payload unchanged.

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// ── WHY vi.mock() BEFORE import ─────────────────────────────────────
// vi.mock() is HOISTED to the top of the file by vitest's transformer.
// Even though it appears here in the source, it actually executes before
// any import statement. This lets us replace the real module with a mock
// BEFORE the module-under-test tries to import it.
//
// In this test we don't need to mock the client module because
// listMessages() receives the client as a parameter — but if the
// module imported other dependencies (like token-validator), we would
// mock those here.

// ── IMPORT AFTER MOCKS ──────────────────────────────────────────────
// Dynamic import ensures the module loads after all vi.mock() calls
// have been registered. For modules that have no hoisted mocks this
// is optional, but it's a good habit to always use dynamic import
// in test files for consistency.
const { listMessages } = await import('../../../src/node/graph/mail.js');

// ── MOCK CLIENT FACTORY ─────────────────────────────────────────────
// The GraphClient exposes get/post/patch/delete plus a userPath getter.
// This factory creates a minimal mock that satisfies the interface.
// Pass `overrides` to customize what the mock returns for each method.
function createMockClient(overrides = {}) {
    return {
        // userPath is '/me' for the authenticated user, or
        // '/users/{email}' when using --as for delegate access.
        userPath: '/me',

        // Each method is a vi.fn() so we can inspect calls later.
        // Default return values match the shape of real Graph responses.
        get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
        post: vi.fn().mockResolvedValue(overrides.post ?? {}),
        patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
        delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
    };
}

describe('listMessages', () => {
    // ── CLEANUP ─────────────────────────────────────────────────────
    // clearAllMocks resets call counts and recorded arguments on every
    // vi.fn(). This prevents test A's calls from leaking into test B.
    afterEach(() => {
        vi.clearAllMocks();
    });

    // ── SUCCESS PATH: default options ───────────────────────────────
    it('should GET from Inbox with default OData params', async () => {
        // ARRANGE: Create a mock client that returns two messages
        const mockMessages = [
            { id: '1', subject: 'Hello', isRead: false },
            { id: '2', subject: 'World', isRead: true },
        ];
        const client = createMockClient({ get: { value: mockMessages } });

        // ACT: Call listMessages with no options (all defaults)
        const result = await listMessages(client);

        // ASSERT 1: The return value is the raw response from client.get
        expect(result.value).toEqual(mockMessages);

        // ASSERT 2: Verify the exact URL that was called.
        // client.get.mock.calls[0][0] is the first argument of the
        // first call to client.get().
        const url = client.get.mock.calls[0][0];

        // Must use the userPath prefix (/me or /users/{email})
        expect(url).toContain('/me/mailFolders/Inbox/messages');

        // Default $top is 25
        expect(url).toContain('$top=25');

        // Default $orderby sorts newest first
        expect(url).toContain('$orderby=receivedDateTime%20desc');

        // Default $select includes the standard mail fields
        expect(url).toContain('$select=');
        expect(url).toContain('subject');
        expect(url).toContain('from');
    });

    // ── SUCCESS PATH: custom folder and unread filter ───────────────
    it('should apply unreadOnly filter when option is set', async () => {
        const client = createMockClient();

        await listMessages(client, {
            folder: 'SentItems',
            unreadOnly: true,
            top: 10,
        });

        const url = client.get.mock.calls[0][0];

        // Folder name is URL-encoded in the path
        expect(url).toContain('/mailFolders/SentItems/messages');

        // unreadOnly adds an OData $filter clause
        expect(url).toContain('$filter=isRead%20eq%20false');

        // Custom top overrides the default 25
        expect(url).toContain('$top=10');
    });

    // ── DELEGATE ACCESS ─────────────────────────────────────────────
    it('should use delegate userPath for shared mailbox access', async () => {
        const client = createMockClient();
        // Simulate --as flag: userPath points to another user's mailbox
        client.userPath = '/users/shared%40example.com';

        await listMessages(client);

        const url = client.get.mock.calls[0][0];

        // The URL must start with the delegate path, not /me
        expect(url).toStartWith('/users/shared%40example.com/mailFolders/');
    });

    // ── ERROR PATH ──────────────────────────────────────────────────
    it('should propagate errors from the Graph client', async () => {
        const client = createMockClient();
        // Simulate a Graph API error (e.g., 403 Forbidden)
        client.get.mockRejectedValue(new Error('Forbidden: insufficient permissions'));

        // The function should NOT swallow the error — it must propagate
        // so that the CLI layer can display it to the user.
        await expect(listMessages(client)).rejects.toThrow('Forbidden');
    });

    // ── VERIFY CALL COUNT ───────────────────────────────────────────
    it('should make exactly one GET request', async () => {
        const client = createMockClient();

        await listMessages(client);

        // listMessages does a single GET — it does NOT follow pagination.
        // (Pagination is handled by client.getAllPages for commands that
        // need it, like search or watch.)
        expect(client.get).toHaveBeenCalledTimes(1);
        expect(client.post).not.toHaveBeenCalled();
    });
});
```

### Example 2: Test with Real Crypto (No Mocks)

This tests the encrypt/decrypt roundtrip using real PBKDF2 — no mocks. Real crypto is essential here because the binary format must be identical between the Node.js and C# implementations.

```javascript
// test/node/security/crypto-format.test.js
//
// PURPOSE: Verify the binary wire format of encrypted data.
// These tests use REAL cryptographic operations (not mocks) because:
//   1. The encrypted format must be byte-compatible with the C# implementation
//   2. A mock would only test our assumptions, not the actual crypto behavior
//   3. We need to verify that random salt/IV produce unique ciphertexts
//
// PERFORMANCE NOTE:
//   PBKDF2 with 310,000 iterations of SHA-512 takes ~300ms per call.
//   Each test that calls encrypt() or decrypt() pays this cost.
//   With ~15 crypto tests, the total is ~4.5 seconds — acceptable for
//   the confidence it provides in cross-implementation compatibility.

import { describe, it, expect } from 'vitest';
import { encrypt, decrypt } from '../../../src/node/security/crypto.js';

// ── BINARY FORMAT CONSTANTS ─────────────────────────────────────────
// The encrypted buffer layout is:
//   [salt: 32 bytes] [iv: 12 bytes] [authTag: 16 bytes] [ciphertext: N bytes]
//
// This format is shared between Node.js and C#. If either side changes
// the layout, cross-implementation decryption will fail — which is
// exactly what these tests catch.
const SALT_LENGTH = 32;
const IV_LENGTH = 12;
const AUTH_TAG_LENGTH = 16;
const HEADER_LENGTH = SALT_LENGTH + IV_LENGTH + AUTH_TAG_LENGTH; // 60 bytes

const TEST_PASSPHRASE = 'test-passphrase-for-unit-tests';

describe('Crypto Binary Format', () => {

    // ── ROUNDTRIP: the fundamental correctness test ─────────────────
    it('should encrypt and decrypt back to the original plaintext', () => {
        const plaintext = 'Hello from outlook-cli! 🎉';

        // encrypt() returns a Buffer containing the full binary payload
        const encrypted = encrypt(plaintext, TEST_PASSPHRASE);

        // decrypt() accepts a Buffer and returns the original UTF-8 string
        const decrypted = decrypt(encrypted, TEST_PASSPHRASE);

        expect(decrypted).toBe(plaintext);
    });

    // ── BINARY LAYOUT: verify header structure ──────────────────────
    it('should produce a buffer with [salt:32][iv:12][authTag:16][ciphertext]', () => {
        const plaintext = 'short message';
        const encrypted = encrypt(plaintext, TEST_PASSPHRASE);

        // The total length must be at least the 60-byte header plus some
        // ciphertext. AES-GCM ciphertext is the same length as plaintext.
        expect(encrypted.length).toBeGreaterThanOrEqual(HEADER_LENGTH + 1);

        // Extract each component by byte offset
        const salt = encrypted.subarray(0, SALT_LENGTH);
        const iv = encrypted.subarray(SALT_LENGTH, SALT_LENGTH + IV_LENGTH);
        const authTag = encrypted.subarray(SALT_LENGTH + IV_LENGTH, HEADER_LENGTH);
        const ciphertext = encrypted.subarray(HEADER_LENGTH);

        // Each component must be the correct length
        expect(salt.length).toBe(32);
        expect(iv.length).toBe(12);
        expect(authTag.length).toBe(16);

        // Ciphertext length equals plaintext length for AES-GCM
        // (GCM is a stream cipher mode — no padding)
        expect(ciphertext.length).toBe(Buffer.byteLength(plaintext, 'utf-8'));
    });

    // ── RANDOM IV/SALT: same plaintext → different ciphertext ───────
    it('should produce different ciphertext for the same input (random IV and salt)', () => {
        const plaintext = 'encrypt me twice';

        // Two encryptions of the same data with the same passphrase
        const enc1 = encrypt(plaintext, TEST_PASSPHRASE);
        const enc2 = encrypt(plaintext, TEST_PASSPHRASE);

        // The full buffers must differ (random salt + random IV)
        expect(enc1.equals(enc2)).toBe(false);

        // Specifically, the salts must differ
        const salt1 = enc1.subarray(0, SALT_LENGTH);
        const salt2 = enc2.subarray(0, SALT_LENGTH);
        expect(salt1.equals(salt2)).toBe(false);

        // And the IVs must differ
        const iv1 = enc1.subarray(SALT_LENGTH, SALT_LENGTH + IV_LENGTH);
        const iv2 = enc2.subarray(SALT_LENGTH, SALT_LENGTH + IV_LENGTH);
        expect(iv1.equals(iv2)).toBe(false);

        // But both must decrypt to the same plaintext
        expect(decrypt(enc1, TEST_PASSPHRASE)).toBe(plaintext);
        expect(decrypt(enc2, TEST_PASSPHRASE)).toBe(plaintext);
    });

    // ── CROSS-IMPLEMENTATION COMPATIBILITY ──────────────────────────
    // This pattern tests the Node.js → C# decrypt path.
    // In a real CI pipeline, the C# test suite would decrypt buffers
    // produced by this Node.js code and vice versa. Here, we verify
    // the structural prerequisites for that to work.
    it('should produce a buffer that a C#-compatible decoder can parse', () => {
        const encrypted = encrypt('interop test data', TEST_PASSPHRASE);

        // C# implementation reads salt, then IV, then authTag, then ciphertext
        // using BinaryReader with fixed offsets. Verify those offsets are correct.
        const salt = encrypted.subarray(0, 32);
        const iv = encrypted.subarray(32, 44);       // 32 + 12 = 44
        const authTag = encrypted.subarray(44, 60);   // 44 + 16 = 60
        const ciphertext = encrypted.subarray(60);

        // None of these should be all-zeros (that would mean randomBytes failed)
        const allZero = Buffer.alloc(32);
        expect(salt.equals(allZero.subarray(0, 32))).toBe(false);
        expect(iv.equals(allZero.subarray(0, 12))).toBe(false);

        // The total must be parseable
        expect(salt.length + iv.length + authTag.length + ciphertext.length)
            .toBe(encrypted.length);
    });

    // ── ERROR PATH: wrong passphrase ────────────────────────────────
    it('should throw on decryption with wrong passphrase', () => {
        const encrypted = encrypt('secret data', TEST_PASSPHRASE);

        // GCM authentication will fail because the derived key is different,
        // which means the auth tag won't match. This is the expected behavior.
        expect(() => decrypt(encrypted, 'wrong-passphrase'))
            .toThrow('Decryption failed');
    });

    // ── EDGE CASE: Unicode and emoji ────────────────────────────────
    it('should handle Unicode content (emoji, CJK, RTL)', () => {
        const unicode = '📧 メール 邮件 بريد 🔐';
        const encrypted = encrypt(unicode, TEST_PASSPHRASE);
        const decrypted = decrypt(encrypted, TEST_PASSPHRASE);

        // UTF-8 encoding must survive the roundtrip intact
        expect(decrypted).toBe(unicode);
    });
});
```

### Example 3: Stress Test — Pagination at Scale

This tests that mail listing and formatting can handle 1000+ messages without excessive memory growth or timeouts. Located in `test/stress/scale/`.

```javascript
// test/stress/scale/mail-pagination.test.js
//
// PURPOSE: Verify that the mail formatting pipeline handles large datasets
// without memory leaks or performance degradation.
//
// TAG: @stress — these tests are heavier than unit tests and may be
// skipped in quick CI runs via SKIP_STRESS=1 environment variable.
//
// PHILOSOPHY: We use MOCKED data (not real Graph API calls) but test
// at realistic scale. This catches O(n²) bugs, memory leaks in
// string concatenation, and pagination boundary errors that only
// appear with large datasets.

import { describe, it, expect } from 'vitest';

// ── SKIP MECHANISM ──────────────────────────────────────────────────
// Stress tests are opt-in in local development. CI runs them on a
// schedule or when the @stress label is applied to a PR.
const SKIP = !!process.env.SKIP_STRESS;

// ── MOCK DATA GENERATOR ─────────────────────────────────────────────
// Generates an array of N realistic-looking message objects that match
// the shape returned by the Microsoft Graph API.
function generateMessages(count) {
    const messages = [];
    for (let i = 0; i < count; i++) {
        messages.push({
            id: `msg-${i.toString().padStart(6, '0')}`,
            subject: `Test message #${i} — ${randomSubject()}`,
            from: {
                emailAddress: {
                    name: `Sender ${i}`,
                    address: `sender${i}@example.com`,
                },
            },
            receivedDateTime: new Date(
                Date.now() - i * 60_000  // Each message 1 minute apart
            ).toISOString(),
            bodyPreview: `Preview of message ${i}. `.repeat(3),
            isRead: i % 3 !== 0,          // 1/3 are unread
            importance: i % 10 === 0 ? 'high' : 'normal',
            flag: { flagStatus: i % 20 === 0 ? 'flagged' : 'notFlagged' },
            hasAttachments: i % 5 === 0,  // 20% have attachments
        });
    }
    return messages;
}

// Helper: generate varied subject lines for realistic data
function randomSubject() {
    const subjects = [
        'Q3 Budget Review',
        'Meeting Notes',
        'RE: Project Update',
        'FW: Action Required',
        'Weekly Standup Agenda',
    ];
    return subjects[Math.floor(Math.random() * subjects.length)];
}

// ── PAGINATION SIMULATION ───────────────────────────────────────────
// Simulates Microsoft Graph pagination by splitting an array into pages
// of `pageSize` items, each with an @odata.nextLink (except the last).
function simulatePages(allItems, pageSize = 100) {
    const pages = [];
    for (let offset = 0; offset < allItems.length; offset += pageSize) {
        const slice = allItems.slice(offset, offset + pageSize);
        const page = { value: slice };
        if (offset + pageSize < allItems.length) {
            // Graph API includes @odata.nextLink for all pages except the last
            page['@odata.nextLink'] = `https://graph.microsoft.com/v1.0/me/messages?$skip=${offset + pageSize}`;
        }
        pages.push(page);
    }
    return pages;
}

describe.skipIf(SKIP)('@stress Mail Pagination at Scale', () => {

    // ── 1000 MESSAGES: basic throughput test ─────────────────────────
    it('should process 1000 messages without timeout', () => {
        const messages = generateMessages(1000);

        const start = performance.now();

        // Simulate what the CLI does: iterate all messages and extract
        // display data (subject, sender, date, flags)
        const displayRows = messages.map((msg) => ({
            id: msg.id,
            subject: msg.subject,
            from: msg.from.emailAddress.address,
            date: msg.receivedDateTime,
            unread: !msg.isRead,
            flagged: msg.flag.flagStatus === 'flagged',
        }));

        const elapsed = performance.now() - start;

        // All 1000 messages must be processed
        expect(displayRows.length).toBe(1000);

        // Must complete in under 2 seconds (typically ~50ms)
        expect(elapsed).toBeLessThan(2000);
    });

    // ── PAGINATION BOUNDARY CONDITIONS ──────────────────────────────
    it('should handle pagination across 10+ pages correctly', () => {
        const totalCount = 1050;  // Not a clean multiple of page size
        const pageSize = 100;
        const allMessages = generateMessages(totalCount);
        const pages = simulatePages(allMessages, pageSize);

        // Should produce 11 pages (10 × 100 + 1 × 50)
        expect(pages.length).toBe(11);

        // First 10 pages have nextLink, last page does not
        for (let i = 0; i < pages.length - 1; i++) {
            expect(pages[i]['@odata.nextLink']).toBeDefined();
        }
        expect(pages[pages.length - 1]['@odata.nextLink']).toBeUndefined();

        // Reassemble all pages and verify no messages were lost
        const reassembled = pages.flatMap((p) => p.value);
        expect(reassembled.length).toBe(totalCount);

        // Verify ordering is preserved (IDs should be sequential)
        for (let i = 0; i < reassembled.length; i++) {
            expect(reassembled[i].id).toBe(`msg-${i.toString().padStart(6, '0')}`);
        }
    });

    // ── MEMORY: verify no unbounded growth ──────────────────────────
    it('should not leak memory when processing 5000 messages', () => {
        // Force GC if available (node --expose-gc), otherwise skip this
        // measurement as it won't be accurate.
        if (global.gc) global.gc();

        const baselineMemory = process.memoryUsage().heapUsed;

        // Process 5000 messages in batches, discarding each batch
        // after extracting summary data — simulating streaming output.
        let processedCount = 0;
        const batchSize = 500;

        for (let batch = 0; batch < 10; batch++) {
            const messages = generateMessages(batchSize);

            // Simulate formatting: extract display fields
            const summaries = messages.map((m) => m.subject + ' — ' + m.from.emailAddress.address);
            processedCount += summaries.length;

            // In a real CLI, each batch is printed and discarded.
            // The summaries array goes out of scope here.
        }

        if (global.gc) global.gc();
        const finalMemory = process.memoryUsage().heapUsed;

        expect(processedCount).toBe(5000);

        // Memory growth should be modest — not proportional to total
        // data processed. Allow 50MB headroom for V8 heap fluctuation.
        const growthMB = (finalMemory - baselineMemory) / 1024 / 1024;
        expect(growthMB).toBeLessThan(50);
    });

    // ── UNIQUE IDS: data integrity at scale ─────────────────────────
    it('should generate messages with unique IDs', () => {
        const messages = generateMessages(5000);
        const ids = new Set(messages.map((m) => m.id));

        // Every message must have a unique ID — duplicates would cause
        // the CLI to overwrite or skip messages.
        expect(ids.size).toBe(5000);
    });
});
```

## When to Use Real Crypto vs Mocks

Choosing between real crypto and mocked crypto affects both test correctness and performance. Here's when to use each approach.

### Use real crypto when:

- **Testing encrypt/decrypt roundtrip** — You need to verify that `encrypt()` produces a buffer that `decrypt()` can reverse. Mocks would only test your assumptions, not the actual algorithm.
- **Testing interoperability** — The Node.js and C# implementations must produce byte-compatible encrypted data. A mock cannot verify that `PBKDF2(passphrase, salt, 310000, 32, 'sha512')` produces the same key in both runtimes.
- **Verifying the binary format** — The wire format `[salt:32][iv:12][authTag:16][ciphertext]` must be exact. Real crypto validates that `Buffer.concat([salt, iv, authTag, ciphertext])` produces a parseable output.
- **Testing edge cases** — Empty plaintext, very large data (1MB+), Unicode content (emoji, CJK), and binary data all exercise different code paths in the crypto module.
- **Verifying randomness** — Each call to `encrypt()` must produce different ciphertext due to random IV and salt. A mock that returns deterministic output cannot test this property.

### Use mocked crypto when:

- **Testing `token-cache.js` logic** — The cache plugin calls `encrypt()` on save and `decrypt()` on load. Your test only cares that it calls them with the right arguments, not that AES-GCM works correctly.
- **Testing `GraphClient` token management** — The client uses the cache to store and retrieve tokens. Mock the cache (which internally uses crypto) to test the client's retry and refresh logic.
- **Testing `AccountManager`** — It reads/writes `accounts.json` and may interact with the encrypted cache. Mock crypto to test the account CRUD logic in isolation.
- **Testing any module where crypto is a transitive dependency** — If your module under test doesn't directly call `encrypt()`/`decrypt()`, mock the crypto layer so your test runs in <1ms instead of 300ms.

### Performance impact

| Approach | Time per test | Reason |
|---|---|---|
| Real crypto | ~300ms | PBKDF2 with 310,000 iterations of SHA-512 |
| Mocked crypto | <1ms | No key derivation, instant return |

**Concrete numbers:**
- The `crypto.test.js` suite has ~15 tests × 300ms = **~4.5 seconds total**. This is acceptable — these tests provide high-confidence interoperability guarantees.
- If you use real crypto in 100 tests that only need it as a dependency, you add **~30 seconds** of unnecessary test time. Those tests should mock crypto instead.
- The full test suite (~750 tests) runs in ~20 seconds. Unnecessary real crypto could nearly triple that to ~50 seconds.

### How to mock crypto

Use `vi.mock()` to replace the crypto module with instant, deterministic functions:

```javascript
// Place this BEFORE importing the module under test
vi.mock('../../../src/node/security/crypto.js', () => ({
    // encrypt: return a tagged string so decrypt can reverse it.
    // This is NOT real encryption — it's just enough to test that
    // the caller passes the right data and uses the result correctly.
    encrypt: vi.fn((data, passphrase) => {
        return Buffer.from(`encrypted:${passphrase}:${data}`);
    }),

    // decrypt: reverse the tagged format from encrypt above.
    decrypt: vi.fn((data, passphrase) => {
        const str = Buffer.isBuffer(data) ? data.toString() : data;
        return str.replace(`encrypted:${passphrase}:`, '');
    }),

    // getPassphrase: return a deterministic passphrase for testing.
    getPassphrase: vi.fn((alias) => `mock-passphrase-${alias ?? 'default'}`),
}));
```

**Why this mock pattern works:**
1. `encrypt` wraps the input in a tagged format, so you can verify the correct data was encrypted.
2. `decrypt` reverses the tag, so code that does `decrypt(encrypt(data))` still gets back the original data.
3. Both are `vi.fn()` so you can assert call counts, arguments, and mock different return values per test.
4. `getPassphrase` returns a predictable string so tests don't depend on the machine's hostname or username.

## NativeAOT Binary Tests

`test/dotnet/native-binary.test.js` tests the published `.exe` by spawning it as a child process:

```javascript
import { execFile } from 'node:child_process';

const BINARY = join(__dirname, '../../publish/win-x64/outlook-cli.exe');

function run(args) {
    return new Promise((resolve) => {
        execFile(BINARY, args, { timeout: 10000 }, (error, stdout, stderr) => {
            resolve({ exitCode: error?.code ?? 0, stdout, stderr });
        });
    });
}

it('should show version', async () => {
    const { stdout } = await run(['--version']);
    expect(stdout.trim()).toMatch(/^\d+\.\d+\.\d+$/);
});

it('should show all mail subcommands in help', async () => {
    const { stdout } = await run(['mail', '--help']);
    for (const cmd of ['inbox', 'read', 'search', 'draft', 'send', 'reply', 'forward', 'move', 'flag', 'mark-read', 'watch']) {
        expect(stdout).toContain(cmd);
    }
});
```

These tests verify **feature parity** between Node.js and C#:
- Same commands exist
- Same options exist
- Same help text structure
- Error handling produces formatted output (not stack traces)
- Exit codes are correct

**Critical**: These tests run against `publish/win-x64/outlook-cli.exe`. If you change C# code but don't republish, you're testing stale code.

## E2E Tests (Real Microsoft Graph)

Located in `test/e2e/`. Gated behind environment variable:

```bash
# Enable E2E tests
OUTLOOK_CLI_E2E=1 npm test

# Or run specific E2E file
OUTLOOK_CLI_E2E=1 npx vitest run test/e2e/mail-lifecycle.test.js
```

These tests:
- Use a real Microsoft account
- Create real drafts, read real inbox, send real emails
- Require valid authentication (`outlook-cli auth login` first)
- Have rate limiting and soak variants in `test/e2e/soak/`

Use `describeE2E` instead of `describe`:
```javascript
import { describeE2E } from './helpers.js';

describeE2E('Mail Lifecycle', () => {
    it('should create and delete a draft', async () => { ... });
});
```

## Stress Tests

Located in `test/stress/`. Categories:

| Directory | Tag | Purpose |
|---|---|---|
| `stress/scale/` | @stress | Large data sets (1000+ messages, deep pagination) |
| `stress/integrity/` | @stress | Data fidelity (message content survives roundtrip, SQLite consistency) |
| `stress/performance/` | @perf | Memory profiles, throughput benchmarks |
| `stress/soak/` | @soak | Long-running stability (hours of continuous sync) |

These use mocked data (not real APIs) but test at scale. They verify that the CLI handles large volumes without memory leaks, data corruption, or performance degradation.

## Common Test Patterns

### Testing Error Handling

Many tests verify that errors produce helpful messages, not stack traces. The pattern:

```javascript
it('should show actionable error when not authenticated', async () => {
    acquireTokenSilently.mockResolvedValue({
        result: null,
        reason: 'interaction_required',
    });

    await expect(inbox(mockClient)).rejects.toThrow(/Run `outlook-cli auth login`/);
});
```

Key principle: every error message should tell the user **what went wrong** and **what to do about it**. Tests enforce this by checking for the suggested fix command in the error message.

### Testing Retry Logic

The GraphClient retries on 401 (re-auth) and 429 (rate limit). Tests verify the retry sequence:

```javascript
it('should retry once on 401 then succeed', async () => {
    mockFetch
        .mockResolvedValueOnce(makeJsonResponse({ error: { code: 'InvalidAuthenticationToken' } }, 401))
        .mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    const result = await client.get('/me/messages');
    expect(mockFetch).toHaveBeenCalledTimes(2);
    expect(result.value).toEqual([]);
});
```

### Testing Output Formatting

Output tests capture stdout and verify the rendered format:

```javascript
it('should format mail list with short IDs', () => {
    const messages = [
        { id: 'AAMk123', subject: 'Test', from: { emailAddress: { name: 'Alice', address: 'alice@test.com' } } },
    ];
    const output = formatMailList(messages);
    expect(output).toContain('#1');
    expect(output).toContain('Test');
    expect(output).toContain('Alice');
});
```

### Debugging Test Failures

```bash
# Run a single failing test with verbose output
npx vitest run -t "should handle 429" --reporter=verbose

# Run with Node.js debugger
node --inspect-brk node_modules/.bin/vitest run -t "should handle 429"

# Print intermediate values (vitest shows console.log output on failure)
it('should parse delta response', () => {
    const result = parseDelta(response);
    console.log('Parsed result:', JSON.stringify(result, null, 2));  // Shows on failure
    expect(result.changes).toHaveLength(3);
});
```

## Test Checklist for PRs

Before committing any change:

- [ ] `npm test` passes (all ~750 tests)
- [ ] If C# changed: `dotnet build src\dotnet` succeeds
- [ ] If C# changed: republish NativeAOT and `npm test` again
- [ ] New behavior has corresponding tests

---

## Shared State Files & Test Isolation

### The Problem

Integration tests run CLI commands back-to-back. Each command is a separate process that reads and writes shared state files in `~/.outlook-cli/`. On Windows, file handles are not released instantly when a process exits, causing:

1. **"File in use" errors** — the next CLI process can't read a file the previous one just wrote
2. **Partial reads** — a reader sees incomplete JSON because the writer hasn't finished
3. **Token cache corruption cascade** — one corrupted write to `cache-{alias}.enc` causes ALL subsequent tests to fail with `AUTH_NO_TOKEN`

### The Fix: AtomicFileHelper (C#)

All .NET shared state file I/O goes through `AtomicFileHelper.cs`:

- **Writes**: Write to temp file (`{target}.{PID}.{random}.tmp`), then atomically replace with `File.Replace` (existing target) or `File.Move` (new file).
- **Reads**: Open with `FileShare.ReadWrite | FileShare.Delete` so concurrent atomic writers are not blocked.
- **Retry**: Both reads and writes retry on `IOException` with exponential backoff (50ms, 100ms, 200ms).

The Node.js implementation already uses this pattern in `token-cache.js` (write-to-temp + rename).

### Files That Use AtomicFileHelper

| File | Why Critical |
|------|-------------|
| `cache-{alias}.enc` | Token cache — corruption causes ALL subsequent tests to fail |
| `last-results.json` | Short ID mapping — written after every mail list command |
| `accounts.json` | Account registry — read by every CLI invocation |
| `aliases.json` | Contact aliases — read during recipient resolution |
| `page-state.json` | Pagination cursor — read-modify-write on paginated commands |
| `delta-{alias}.json` | Watch delta tokens — written after every poll cycle |
| `.last-version.json` | Version stamp — written on every CLI invocation |

**Rule**: Never use `File.WriteAllText`, `File.WriteAllBytesAsync`, or `File.ReadAllText` for shared state files. Always use `AtomicFileHelper`.

---

## Vitest 4 Configuration

The project uses Vitest 4.x. Key configuration in `vitest.config.js`:

```javascript
export default defineConfig({
  test: {
    fileParallelism: false,  // Sequential execution — shared state files
    pool: 'forks',           // Process isolation between test files
  }
});
```

**Why `fileParallelism: false`**: Both Node.js and .NET tests share state files (`last-results.json`, `page-state.json`, `accounts.json`). Parallel file execution causes race conditions on these files, producing intermittent failures that are extremely hard to debug.

**Why `pool: 'forks'`**: Each test file runs in its own child process. This provides isolation (one test file's `vi.mock()` calls don't affect another) and matches the real CLI execution model (each command is a separate process).

**Migration note**: Vitest 4 removed `poolOptions.forks.singleFork`. The replacement is `fileParallelism: false` as a top-level option. See COMMON-PITFALLS.md #31 for details.
- [ ] Tests cover the happy path AND at least one error/edge case
- [ ] No tests depend on network access
- [ ] Temp directories cleaned up in afterEach
- [ ] Test names start with "should"

## Writing Your First Test — Step by Step

A complete walkthrough for adding a new test to outlook-cli. We'll test a hypothetical `getMessage` function from `src/node/graph/mail.js` as an example.

### Step 1: Create the test file

Test file paths mirror the `src/node/` structure:

| Source file | Test file |
|---|---|
| `src/node/graph/mail.js` | `test/node/graph/mail.test.js` |
| `src/node/auth/msal-client.js` | `test/node/auth/msal-client.test.js` |
| `src/node/security/crypto.js` | `test/node/security/crypto.test.js` |
| `src/node/output/formatter.js` | `test/node/output/formatter.test.js` |

Create the file in the correct directory. If the directory doesn't exist, create it.

### Step 2: Import vitest and set up mocks

Start by importing vitest's test API, then identify and mock every external dependency your module uses.

```javascript
// test/node/graph/mail-get.test.js

// ── VITEST IMPORTS ──────────────────────────────────────────────────
// Import everything you need from vitest. The full set is:
//   describe  — group related tests
//   it        — define a single test case
//   expect    — make assertions
//   vi        — create mocks, spies, stubs, and fake timers
//   beforeEach / afterEach — setup and teardown per test
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// ── IDENTIFY DEPENDENCIES ───────────────────────────────────────────
// Look at the imports in src/node/graph/mail.js. If it imports from
// other src/node/ modules, you may need to mock those. For mail.js,
// the function takes a client parameter so we don't need to mock
// the client module — we'll create a mock object directly.
//
// If your module under test imports the token validator:
//   vi.mock('../../../src/node/security/token-validator.js', () => ({
//       validateTokenScopes: vi.fn(),
//   }));
//
// If your module under test uses fetch directly:
//   const mockFetch = vi.fn();
//   vi.stubGlobal('fetch', mockFetch);
```

### Step 3: Import the module under test

Always use dynamic `await import()` to ensure mocks are registered before the module loads. This matters because vitest hoists `vi.mock()` calls, but dynamic imports happen at runtime after the hoisting.

```javascript
// ── IMPORT AFTER MOCKS ──────────────────────────────────────────────
// Use dynamic import so the module sees our mocked dependencies.
// Destructure only the functions you're testing.
const { getMessage } = await import('../../../src/node/graph/mail.js');

// IMPORTANT: Always use the .js extension in import paths.
// This project is ESM ("type": "module") and Node.js requires
// explicit file extensions for ESM imports.
//
// ✅ await import('../../../src/node/graph/mail.js')
// ❌ await import('../../../src/node/graph/mail')     ← will fail
```

### Step 4: Write describe/it blocks

Structure your tests with one `describe` block per module or function, and one `it` block per behavior. Follow the Arrange-Act-Assert pattern.

```javascript
// ── MOCK CLIENT FACTORY ─────────────────────────────────────────────
// Create this helper before the describe block. It produces a mock
// GraphClient object with vi.fn() methods you can inspect and control.
function createMockClient(overrides = {}) {
    return {
        userPath: '/me',
        get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
        post: vi.fn().mockResolvedValue(overrides.post ?? {}),
        patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
        delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
    };
}

describe('getMessage', () => {

    // ── HAPPY PATH ──────────────────────────────────────────────────
    it('should fetch a single message by ID', async () => {
        // ARRANGE: Set up a mock client that returns a specific message
        const mockMessage = {
            id: 'AAMkAGI2',
            subject: 'Quarterly Review',
            from: { emailAddress: { name: 'Boss', address: 'boss@company.com' } },
            body: { contentType: 'html', content: '<p>See attached.</p>' },
        };
        const client = createMockClient({ get: mockMessage });

        // ACT: Call the function under test
        const result = await getMessage(client, 'AAMkAGI2');

        // ASSERT: Verify the return value
        expect(result.subject).toBe('Quarterly Review');

        // ASSERT: Verify the correct Graph API URL was called
        const url = client.get.mock.calls[0][0];
        expect(url).toContain('/me/messages/AAMkAGI2');
    });

    // ── ERROR PATH ──────────────────────────────────────────────────
    it('should throw when message is not found', async () => {
        // ARRANGE: Simulate a 404 from the Graph API
        const client = createMockClient();
        client.get.mockRejectedValue(new Error('Not Found'));

        // ACT + ASSERT: Verify the error propagates
        await expect(getMessage(client, 'nonexistent'))
            .rejects.toThrow('Not Found');
    });

    // ── EDGE CASE ───────────────────────────────────────────────────
    it('should handle messages with no body', async () => {
        const client = createMockClient({
            get: { id: 'no-body', subject: 'Empty', body: null },
        });

        const result = await getMessage(client, 'no-body');

        // The function should not crash on null body
        expect(result.id).toBe('no-body');
        expect(result.body).toBeNull();
    });
});
```

### Step 5: Handle cleanup

Add `beforeEach` and `afterEach` hooks to prevent test pollution. Every test must start with a clean slate.

```javascript
describe('getMessage', () => {

    // ── SETUP ───────────────────────────────────────────────────────
    beforeEach(() => {
        // Reset all mock call counts and recorded arguments.
        // Without this, test B might see call records from test A.
        vi.clearAllMocks();

        // If your tests write files, create a unique temp directory:
        // mkdirSync(testDir, { recursive: true });
    });

    // ── TEARDOWN ────────────────────────────────────────────────────
    afterEach(() => {
        // Restore any stubbed globals (fetch, process.env, etc.)
        vi.restoreAllMocks();

        // If your tests created files, clean up:
        // rmSync(testDir, { recursive: true, force: true });
    });

    // ... it() blocks go here ...
});
```

### Step 6: Run and verify

Run your test file in isolation first, then run the full suite to check for regressions.

```bash
# Run just your new test file
npx vitest run test/node/graph/mail-get.test.js

# Run all tests in the same module directory
npx vitest run test/node/graph/

# Run the full test suite — must still pass
npm test

# If debugging a failure, use verbose mode for more detail
npm run test:verbose
```

**Common pitfalls and fixes:**

| Problem | Cause | Fix |
|---|---|---|
| `ERR_MODULE_NOT_FOUND` | Missing `.js` extension in import | Add `.js` to all import paths |
| `TypeError: x is not a function` | Module wasn't mocked before import | Move `vi.mock()` above the `await import()` |
| Test passes alone, fails in suite | Shared state between tests | Add `vi.clearAllMocks()` in `beforeEach` |
| `fetch is not defined` | Forgot to stub global fetch | Add `vi.stubGlobal('fetch', vi.fn())` |
| Assertion on wrong call | Multiple tests share mock state | Use `vi.clearAllMocks()` or check specific `mock.calls` index |
| Test hangs forever | Forgot to `await` an async function | Add `await` before the function call |
| `Cannot use import statement outside a module` | File not recognized as ESM | Verify `"type": "module"` in package.json |

### Complete template

Here's the full file assembled as a copy-paste starting point:

```javascript
// test/node/graph/mail-get.test.js
//
// Tests for getMessage() from src/node/graph/mail.js
// Run: npx vitest run test/node/graph/mail-get.test.js

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// ── MOCKS (before imports) ──────────────────────────────────────────
// Mock any modules that your subject imports. vi.mock() is hoisted
// by vitest so it runs before any import statement.
//
// Uncomment and adapt if your module imports other src/node/ modules:
// vi.mock('../../../src/node/security/token-validator.js', () => ({
//     validateTokenScopes: vi.fn(),
// }));

// ── MODULE UNDER TEST ───────────────────────────────────────────────
const { getMessage } = await import('../../../src/node/graph/mail.js');

// ── HELPERS ─────────────────────────────────────────────────────────
function createMockClient(overrides = {}) {
    return {
        userPath: '/me',
        get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
        post: vi.fn().mockResolvedValue(overrides.post ?? {}),
        patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
        delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
    };
}

// ── TESTS ───────────────────────────────────────────────────────────
describe('getMessage', () => {
    beforeEach(() => {
        vi.clearAllMocks();
    });

    afterEach(() => {
        vi.restoreAllMocks();
    });

    it('should fetch a single message by ID', async () => {
        const mockMessage = {
            id: 'AAMkAGI2',
            subject: 'Quarterly Review',
            body: { contentType: 'text', content: 'Hello' },
        };
        const client = createMockClient({ get: mockMessage });

        const result = await getMessage(client, 'AAMkAGI2');

        expect(result.subject).toBe('Quarterly Review');
        expect(client.get.mock.calls[0][0]).toContain('/me/messages/AAMkAGI2');
    });

    it('should throw when the message does not exist', async () => {
        const client = createMockClient();
        client.get.mockRejectedValue(new Error('Not Found'));

        await expect(getMessage(client, 'nonexistent'))
            .rejects.toThrow('Not Found');
    });
});
```

## COM Bridge Tests

### Test Matrix: Graph vs Bridge

The test suite has a provider dimension — tests run against **Graph API** (default) or **COM Bridge**:

| Category | Directory | Provider | Description |
|----------|-----------|----------|-------------|
| Unit — Graph | `test/unit/graph/` | Graph | Graph API client, endpoints, auth |
| Unit — Bridge | `test/unit/bridge/` | Bridge | HMAC security, API contracts, mock server |
| Unit — Shared | `test/unit/` (root) | Both | Config, output, formatting — provider-independent |

### Bridge Test Files

```bash
npx vitest run test/unit/bridge/              # Run all bridge tests
npx vitest run test/unit/bridge/security      # HMAC + auth only
npx vitest run test/unit/bridge/mock-server   # Mock HTTP server tests
```

**`test/unit/bridge/security.test.js`** (41 tests)
- HMAC-SHA256 computation and verification
- Auth header creation, parsing, round-trip consistency
- Timestamp validation (fresh, expired, future, malformed)
- Access mode enforcement (read-only blocks POST/DELETE/PATCH)
- Send controls: recipient whitelists/blocklists, max recipients, glob matching

**`test/unit/bridge/api-contract.test.js`** (27 tests)
- JSON shape contracts for all bridge responses (mail, calendar, contacts)
- Validates required fields, nested objects, data types
- Attachment metadata shape, error response format
- Consumer contract: bridge responses must be parseable by CLI providers

**`test/unit/bridge/mock-server.test.js`** (18 tests)
- Mock HTTP bridge server with HMAC auth enforcement
- Read-only mode blocks write operations (POST/DELETE return 403)
- All endpoint routing: mail list/read/folders/search/draft/send/delete,
  calendar events, contacts search
- WHY route ordering: specific paths (`/api/mail/folders`, `/api/mail/search`)
  checked BEFORE generic `/api/mail/[^/]+` pattern to avoid false matches

**`test/unit/bridge/provider-config.test.js`** (22 tests)
- Provider field defaults ("graph" when unset)
- Bridge config validation (bridgeUrl required, bridgeSecret required)
- Test matrix documentation: which tests apply to which provider
- Config inheritance with provider override

### Environment Variables for Testing

| Variable | Purpose | Default | Required For |
|----------|---------|---------|-------------|
| `OUTLOOK_CLI_E2E` | Enable integration tests | unset (tests skip) | Integration tests |
| `OUTLOOK_CLI_TEST_ACCOUNT` | Account alias for E2E tests | none | Integration tests |
| `OUTLOOK_CLI_BIN` | Path to CLI binary | `node bin/outlook-cli.js` | Cross-runtime testing |
| `OUTLOOK_CLI_PROVIDER` | Force provider type | `graph` | Bridge integration |
| `OUTLOOK_CLI_BRIDGE_URL` | Bridge server URL | none | Bridge integration |
| `OUTLOOK_CLI_BRIDGE_SECRET` | Bridge shared secret | none | Bridge integration |
| `OUTLOOK_CLI_PASSPHRASE` | Override cache passphrase | auto-derived from hostname | Debugging crypto |
| `OUTLOOK_CLI_TELEMETRY` | Enable telemetry collection | `0` (disabled) | Telemetry tests |
| `AZURE_LOG_LEVEL` | MSAL debug logging level | none | Auth debugging |

**Common mistake**: Setting `OUTLOOK_CLI_E2E=1` without `OUTLOOK_CLI_TEST_ACCOUNT` — tests will try to use the default account which may not exist or be authenticated.

### Bridge Integration Testing (Future)

When a real bridge is available for testing, set these environment variables:

```bash
# Point CLI at bridge instead of Graph API
export OUTLOOK_CLI_PROVIDER=bridge
export OUTLOOK_CLI_BRIDGE_URL=http://localhost:8465
export OUTLOOK_CLI_BRIDGE_SECRET=your-shared-secret

# Run integration tests against bridge
OUTLOOK_CLI_E2E=1 npm test
```

The same integration test suite runs against both providers. Bridge-specific
behaviors (COM EntryIDs vs Graph IDs, poll-based watch vs delta queries) are
tested in `test/unit/bridge/` only.
