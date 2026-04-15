# Testing — outlook-cli

## Test Framework

**Vitest 4.x** with Jest-compatible API. No vitest.config file — defaults work. The project is ESM (`"type": "module"`).

```bash
npm test                                          # Run all tests
npm run test:verbose                              # With detailed reporter
npx vitest run test/node/graph/client.test.js     # Single file
npx vitest run -t "should handle network"         # Pattern match
npx vitest run test/node/graph/                   # All in directory
npm run test:watch                                # Watch mode (re-runs on save)
npm run test:coverage                             # Coverage report
```

## Test Organization

```
test/node/           → Unit tests for Node.js modules (mirrors src/node/ structure)
test/dotnet/         → NativeAOT binary tests (vitest spawning the .exe)
test/shared/         → CLI integration tests (work with either runtime)
test/e2e/            → Real API tests (gated behind OUTLOOK_CLI_E2E=1)
test/stress/         → Scale, performance, integrity, soak tests
```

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

These use mocked data (not real APIs) but test at scale.

## Test Checklist for PRs

Before committing any change:

- [ ] `npm test` passes (all ~750 tests)
- [ ] If C# changed: `dotnet build src\dotnet` succeeds
- [ ] If C# changed: republish NativeAOT and `npm test` again
- [ ] New behavior has corresponding tests
- [ ] Tests cover the happy path AND at least one error/edge case
- [ ] No tests depend on network access
- [ ] Temp directories cleaned up in afterEach
- [ ] Test names start with "should"
