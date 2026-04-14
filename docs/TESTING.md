# Testing Guide

This document explains how to run, write, and debug tests for `outlook-cli`.

## Quick Start

```bash
# Install dependencies (if you haven't already)
npm install

# Run all tests
npm test

# Run tests with detailed output (shows every test name and result)
npm run test:verbose

# Run tests in watch mode (re-runs when files change)
npm run test:watch

# Run a specific test file
npx vitest run test/crypto.test.js

# Run tests matching a name pattern
npx vitest run -t "should encrypt"
```

## Test Framework

We use [Vitest](https://vitest.dev/) — it's compatible with the Jest API but natively supports ES modules (which this project uses). No Babel or transpilation step is required.

### Why Vitest?

- Native ESM support (the project uses `"type": "module"`)
- Fast — uses Vite's module resolution
- Jest-compatible `describe`/`it`/`expect` API
- Built-in mocking with `vi.mock()` and `vi.spyOn()`
- Watch mode with HMR for instant re-runs

## Test Structure

```
test/
├── aliases.test.js          # Contact alias CRUD + resolution
├── account-manager.test.js  # Multi-account add/remove/default
├── crypto.test.js           # AES-256-GCM encrypt/decrypt roundtrips
├── formatter.test.js        # Basic text output formatting
├── formatter-detailed.test.js  # Per-type formatting (mail, calendar, etc.)
├── input.test.js            # JSON input file loading + merging
├── render.test.js           # Markdown + HTML output renderers
├── token-cache.test.js      # Encrypted MSAL cache persistence
└── token-validator.test.js  # JWT scope validation (Mail.Send rejection)
```

### What Each Test File Covers

| File | Module Under Test | Key Scenarios |
|---|---|---|
| `crypto.test.js` | `src/security/crypto.js` | Roundtrip encrypt/decrypt, wrong passphrase, tampered data, unicode, large payloads, machine passphrase derivation |
| `token-validator.test.js` | `src/security/token-validator.js` | JWT decoding, forbidden scope detection (`Mail.Send`), allowed scopes (`Mail.Send.Shared`), opaque token handling, MSAL result validation |
| `token-cache.test.js` | `src/auth/token-cache.js` | Encrypt-to-file roundtrip, re-encrypt, wrong passphrase, missing file, large payloads |
| `account-manager.test.js` | `src/accounts/manager.js` | Add/remove accounts, set default, list, singleton reset |
| `aliases.test.js` | `src/contacts/aliases.js` | Set/get/remove aliases, case-insensitivity, `resolveAlias`, `resolveRecipients`, delegate userPath |
| `formatter.test.js` | `src/output/formatter.js` | Text/JSON format selection, message list table |
| `formatter-detailed.test.js` | `src/output/formatter.js` | All format types: mailList, mailDetail, eventList, eventDetail, folderList, contactList, calendarList, generic |
| `input.test.js` | `src/input.js` | File loading, stdin (`-`), merge precedence, body resolution, auto-detect HTML |
| `render.test.js` | `src/output/render.js` + `markdown.js` + `html.js` | Markdown tables, HTML tables, escaping, empty data, file output |

## Diagnosing Failures

### Step 1: Run with verbose output

```bash
npm run test:verbose
```

This shows each test name with ✓ (pass) or × (fail), along with the full error message and stack trace for failures.

### Step 2: Run just the failing test file

```bash
npx vitest run test/token-validator.test.js
```

### Step 3: Run a single test by name

```bash
npx vitest run -t "should reject token with Mail.Send"
```

### Step 4: Debug with `console.log`

Vitest shows `console.log` output inline with test results. Add logging to the test or the source code to trace the issue.

### Step 5: Use watch mode for rapid iteration

```bash
npx vitest test/token-validator.test.js
```

This re-runs the test every time you save a file. Faster than repeatedly running `npm test`.

### Common Failure Patterns

#### "Module not found" errors
- Check that the import path is correct and uses `.js` extension (required for ESM)
- Run `npm install` to ensure dependencies are installed

#### Crypto tests are slow
- This is expected. PBKDF2 with 310K iterations takes ~300ms per operation. The tests exercise real crypto, not mocks, to catch integration bugs.

#### Test expects a specific scope to be forbidden/allowed
- Check `src/security/token-validator.js` → `FORBIDDEN_SCOPES` array
- If you add or remove a forbidden scope, update the corresponding test in `test/token-validator.test.js`

#### Alias tests fail with "vi.mock" warnings
- The tests use `vi.mock('os')` inside `beforeEach` to redirect `homedir()` to a temp directory. Vitest hoists the mock. The warning is informational and does not affect results.

#### Tests pass locally but fail in CI
- Ensure Node.js 20+ is installed
- Ensure `npm install` has been run
- The tests are self-contained — they create temp directories and clean up after themselves. No network access or real Microsoft auth is required.

## Writing New Tests

### Convention

```javascript
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

describe('Feature Name', () => {
  it('should do the expected thing', () => {
    const result = myFunction(input);
    expect(result).toBe(expectedOutput);
  });

  it('should handle edge case', () => {
    expect(() => myFunction(badInput)).toThrow('error message');
  });
});
```

### Guidelines

1. **Test file naming:** `test/<module-name>.test.js` — matches the source module it tests
2. **Test isolation:** Each test should be independent. Use `beforeEach`/`afterEach` to set up and tear down state. Never rely on test execution order.
3. **No network calls:** Unit tests must not call the Graph API or Microsoft auth. Mock external dependencies using `vi.mock()`.
4. **Real crypto:** Crypto tests use actual encryption (not mocks) to catch integration bugs. Accept the ~300ms overhead per crypto test.
5. **Temp directories:** Tests that write to disk should create a unique temp directory and clean up in `afterEach`.
6. **Clear test names:** Use `should <expected behavior>` format. The test name should explain what's being verified without reading the code.

### Testing a New Module

1. Create `test/<module-name>.test.js`
2. Import the module under test
3. Write `describe` blocks for each logical group
4. Write `it` blocks for each scenario (happy path, edge cases, errors)
5. Run: `npx vitest run test/<module-name>.test.js`
6. Verify: `npm test` (all tests still pass)

### Example: Adding a Test for a New Graph API Function

```javascript
import { describe, it, expect, vi } from 'vitest';

describe('listMessages', () => {
  it('should call the correct Graph API endpoint', async () => {
    // Create a mock Graph client
    const mockClient = {
      userPath: '/me',
      get: vi.fn().mockResolvedValue({
        value: [{ id: '1', subject: 'Test' }],
      }),
    };

    const { listMessages } = await import('../src/graph/mail.js');
    const messages = await listMessages(mockClient, { folder: 'Inbox', top: 10 });

    expect(mockClient.get).toHaveBeenCalledOnce();
    expect(mockClient.get.mock.calls[0][0]).toContain('/me/mailFolders/Inbox/messages');
    expect(messages).toHaveLength(1);
    expect(messages[0].subject).toBe('Test');
  });
});
```

## Test Coverage

To see which lines of code are covered by tests:

```bash
npm run test:coverage
```

This requires `@vitest/coverage-v8` (install with `npm install -D @vitest/coverage-v8` if needed).

## Live Testing (Manual)

After making code changes, test against a real Outlook account:

```bash
# Verify auth still works
node bin/outlook-cli.js auth status

# Test mail commands
node bin/outlook-cli.js mail inbox --top 5
node bin/outlook-cli.js mail folders
node bin/outlook-cli.js mail search "test"

# Test calendar
node bin/outlook-cli.js calendar today

# Test contacts aliases
node bin/outlook-cli.js contacts alias set testuser test@example.com
node bin/outlook-cli.js contacts alias list
node bin/outlook-cli.js contacts alias remove testuser

# Test output formats
node bin/outlook-cli.js mail inbox --json
node bin/outlook-cli.js mail inbox --format markdown
node bin/outlook-cli.js mail inbox --format html --output test-output.html
```

## CI Integration

For GitHub Actions or similar CI systems:

```yaml
- name: Install dependencies
  run: npm install

- name: Run tests
  run: npm test
```

No secrets or auth tokens are needed for the test suite — all tests are offline and self-contained.
