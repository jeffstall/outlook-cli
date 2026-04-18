# Test Architecture

How tests are organized, how to run them, and how to add new tests.

## Running Tests

### Node.js Unit Tests

```bash
npm test                  # Run all tests
npm run test:verbose      # Verbose reporter
npm run test:watch        # Re-run on file changes
npm run test:coverage     # Generate coverage report
```

The test runner is [vitest](https://vitest.dev/).

### Integration Tests

Integration tests in `test/shared/` spawn the CLI binary and verify stdout/stderr output. By default they test the Node.js implementation:

```bash
npm test -- test/shared/cli.test.js
```

To test the .NET implementation, set the `OUTLOOK_CLI_BIN` environment variable:

```bash
# PowerShell
$env:OUTLOOK_CLI_BIN = "dotnet run --project src/dotnet --"
npm test -- test/shared/cli.test.js

# Or point at a published NativeAOT binary
$env:OUTLOOK_CLI_BIN = "./publish/win-x64/outlook-cli.exe"
npm test -- test/shared/cli.test.js
```

### Unified Build Script

```powershell
.\build.ps1 node -TestOnly       # Node.js tests only
.\build.ps1 dotnet -TestOnly     # .NET build + integration tests
.\build.ps1 all                  # Build + test both
```

## Test Directory Structure

```
test/
├── node/                        # Node.js unit tests
│   ├── accounts/                # Account management tests
│   ├── auth/                    # Authentication tests
│   ├── contacts/                # Contact search and alias tests
│   ├── graph/                   # Graph API client tests
│   ├── input.test.js            # JSON input parsing tests
│   ├── output/                  # Output formatter tests
│   ├── security/                # Security model tests
│   └── watch/                   # Watch mode / delta query tests
├── unit/
│   └── bridge/                  # COM Bridge tests (108 tests)
│       ├── security.test.js     # HMAC auth, access mode, send controls (41 tests)
│       ├── api-contract.test.js # JSON shape contracts for all operations (27 tests)
│       ├── mock-server.test.js  # Mock bridge HTTP server + routing (18 tests)
│       └── provider-config.test.js # Provider config validation (22 tests)
└── shared/                      # Cross-implementation integration tests
    └── cli.test.js              # CLI integration tests (spawn binary)
```

### Test Categories

| Directory | Tests | Scope |
|---|---|---|
| `test/node/security/` | Permission validation, forbidden scopes, send\_to whitelist | Unit |
| `test/node/graph/` | Graph API request construction, response parsing | Unit |
| `test/node/output/` | Output formatters (text, json, markdown, html) | Unit |
| `test/node/accounts/` | Account add, remove, list, set-default, parent chains | Unit |
| `test/node/contacts/` | Contact search, alias CRUD | Unit |
| `test/node/watch/` | Delta query logic, watch mode behavior | Unit |
| `test/node/auth/` | Token acquisition, cache management | Unit |
| `test/node/input.test.js` | `--input` JSON file parsing, stdin piping | Unit |
| `test/unit/bridge/` | COM Bridge HMAC, API contracts, mock server, config | Unit |
| `test/shared/cli.test.js` | End-to-end CLI invocation, exit codes, output | Integration |

### Provider Test Matrix

Tests are organized by provider dimension:

| Provider | Unit Tests | Integration Tests |
|---|---|---|
| Graph API | `test/node/graph/` | `test/shared/cli.test.js` (default) |
| COM Bridge | `test/unit/bridge/` | Set `OUTLOOK_CLI_PROVIDER=bridge` + bridge env vars |
| Both | `test/node/` (shared: output, config, security) | Same CLI commands, different backend |

## Test Conventions

### Framework

Tests use **vitest** with `describe`/`it`/`expect`:

```javascript
import { describe, it, expect } from 'vitest';

describe('formatInbox', () => {
  it('should format messages as text table', () => {
    const result = formatInbox(messages, 'text');
    expect(result).toContain('Subject');
    expect(result).toContain('alice@example.com');
  });
});
```

### Mocking

Use vitest's built-in mocking for file system and network operations:

```javascript
import { vi } from 'vitest';

vi.mock('fs', () => ({
  readFileSync: vi.fn(() => '{"accounts": {}}'),
  writeFileSync: vi.fn(),
  existsSync: vi.fn(() => true),
}));
```

### Naming

- Test files are named `*.test.js`
- Test files mirror the source structure (e.g., `src/node/output/` → `test/node/output/`)
- Describe blocks match the module or function being tested
- It blocks describe the expected behavior

## Adding New Tests

### 1. Unit Test (Node.js)

Create a test file that mirrors the source file location:

```
src/node/graph/mail.js  →  test/node/graph/mail.test.js
```

```javascript
import { describe, it, expect, vi } from 'vitest';
import { buildSearchQuery } from '../../src/node/graph/mail.js';

describe('buildSearchQuery', () => {
  it('should escape special characters', () => {
    const query = buildSearchQuery('from:"alice"');
    expect(query).toContain('from');
  });
});
```

### 2. Integration Test

Add test cases to `test/shared/cli.test.js`. Integration tests spawn the CLI binary and check output:

```javascript
import { execSync } from 'child_process';

const bin = process.env.OUTLOOK_CLI_BIN || 'node bin/outlook-cli.js';

describe('CLI integration', () => {
  it('should show help', () => {
    const output = execSync(`${bin} --help`, { encoding: 'utf-8' });
    expect(output).toContain('outlook-cli');
  });
});
```

### 3. Run Your New Test

```bash
# Run a specific test file
npm test -- test/node/graph/mail.test.js

# Run tests matching a pattern
npm test -- --grep "buildSearchQuery"
```

## Related Documentation

- [src-node.md](src-node.md) — Node.js implementation details
- [src-dotnet.md](src-dotnet.md) — .NET implementation details
- [TESTING.md](TESTING.md) — Additional testing notes
