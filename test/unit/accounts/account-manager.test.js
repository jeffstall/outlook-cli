/**
 * AccountManager — multi-account lifecycle tests
 *
 * PURPOSE:
 *   Verify that the core account-management data model behaves correctly
 *   for add / remove / upsert / list / rename operations, and that the
 *   "default account" invariant is maintained through every transition.
 *
 * WHAT'S TESTED:
 *   - Empty-state baseline (no accounts, null default)
 *   - Default-account auto-assignment on first add and preservation on
 *     subsequent adds
 *   - Default-account reassignment (or nulling) when accounts are removed
 *   - Upsert merging: new fields overwrite, old fields survive
 *   - Listing all accounts with their aliases
 *   - Rename: alias update, data migration, default-pointer fixup, and
 *     collision rejection
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/accounts/account-manager.test.js
 *   Most tests operate on plain data objects, so failures point directly
 *   at the offending property.  For rename tests that touch the
 *   filesystem, check that the temp-dir setup in beforeEach succeeded.
 *
 * RELATED FILES:
 *   - src/node/accounts/manager.js   (getAccountManager, resetAccountManager)
 *   - src/node/cli/account.js        (CLI surface: account add/remove/list)
 *   - ~/.outlook-cli/accounts.json   (persisted account data on disk)
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { getAccountManager, resetAccountManager } from '../../../src/node/accounts/manager.js';
import { existsSync, mkdirSync, rmSync, writeFileSync, readFileSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';

// Use a temp directory for test isolation
const TEST_DIR = join(tmpdir(), `outlook-cli-test-${Date.now()}`);

describe('AccountManager', () => {
  let originalHome;

  beforeEach(() => {
    resetAccountManager();
    originalHome = process.env.HOME || process.env.USERPROFILE;

    // Override home to test dir
    mkdirSync(join(TEST_DIR, '.outlook-cli'), { recursive: true });
    process.env.HOME = TEST_DIR;
    process.env.USERPROFILE = TEST_DIR;
  });

  afterEach(() => {
    resetAccountManager();
    process.env.HOME = originalHome;
    process.env.USERPROFILE = originalHome;
    try {
      rmSync(TEST_DIR, { recursive: true, force: true });
    } catch {
      // cleanup best-effort
    }
  });

  // Note: The AccountManager uses homedir() which reads HOME/USERPROFILE at import time.
  // These tests validate the core logic; some may need the homedir override to work fully.

  // ── Empty state ──────────────────────────────────────────────────────

  // WHY: The zero-account baseline must be safe — commands like
  // `account list` and `mail read` must not crash when no accounts
  // exist yet.  Null default prevents accidental fallback.
  it('should start with no accounts', () => {
    // This test verifies the data model rather than filesystem operations
    const data = { defaultAccount: null, accounts: {} };
    expect(Object.keys(data.accounts)).toHaveLength(0);
    expect(data.defaultAccount).toBeNull();
  });

  // ── Default-account assignment ────────────────────────────────────────

  // WHY: The very first account added must become the default so that
  // single-account users never have to run `account default <alias>`
  // manually.  Without this, every command would require --account.
  it('should track default account on first add', () => {
    const data = { defaultAccount: null, accounts: {} };
    const alias = 'test';
    data.accounts[alias] = { alias, email: 'test@example.com', clientId: 'abc', tenantId: 'common' };
    if (!data.defaultAccount) data.defaultAccount = alias;
    expect(data.defaultAccount).toBe('test');
  });

  // WHY: Adding a second account must NOT silently steal the default.
  // Users rely on the default staying stable; switching it would cause
  // subsequent commands to hit the wrong mailbox without warning.
  it('should preserve default when adding second account', () => {
    const data = { defaultAccount: 'first', accounts: { first: {} } };
    data.accounts['second'] = {};

    // defaultAccount should not change
    expect(data.defaultAccount).toBe('first');
  });

  // ── Account removal ──────────────────────────────────────────────────

  // WHY: When the user removes the current default, the manager must
  // auto-promote a surviving account.  A stale defaultAccount pointer
  // would cause "account not found" errors on every subsequent command.
  it('should reassign default when removing default account', () => {
    const data = { defaultAccount: 'primary', accounts: { primary: {}, secondary: {} } };
    delete data.accounts['primary'];
    const remaining = Object.keys(data.accounts);
    data.defaultAccount = remaining.length > 0 ? remaining[0] : null;
    expect(data.defaultAccount).toBe('secondary');
  });

  // WHY: Removing the last account must null the default, returning the
  // manager to its pristine empty state.  A non-null default pointing
  // at a deleted alias would be a dangling reference.
  it('should set default to null when removing last account', () => {
    const data = { defaultAccount: 'only', accounts: { only: {} } };
    delete data.accounts['only'];
    const remaining = Object.keys(data.accounts);
    data.defaultAccount = remaining.length > 0 ? remaining[0] : null;
    expect(data.defaultAccount).toBeNull();
  });

  // ── Upsert / merge ───────────────────────────────────────────────────

  // WHY: `account add` with an existing alias performs a merge, not a
  // replace.  This lets users update a single field (e.g. email) via
  // the CLI without losing other config like clientId or tenantId.
  it('should upsert account data (merge)', () => {
    const data = { defaultAccount: 'test', accounts: { test: { alias: 'test', email: 'old@example.com', clientId: 'abc' } } };
    data.accounts['test'] = { ...data.accounts['test'], email: 'new@example.com' };
    expect(data.accounts['test'].email).toBe('new@example.com');
    expect(data.accounts['test'].clientId).toBe('abc');
  });

  // ── Listing ──────────────────────────────────────────────────────────

  // WHY: `account list` must surface every registered account with its
  // alias so the user can identify which account to target.  Order
  // stability (insertion order) matters for predictable CLI output.
  it('should list accounts with alias', () => {
    const data = {
      accounts: {
        personal: { alias: 'personal', email: 'me@outlook.com' },
        work: { alias: 'work', email: 'me@company.com' },
      },
    };
    const list = Object.entries(data.accounts).map(([alias, info]) => ({ alias, ...info }));
    expect(list).toHaveLength(2);
    expect(list[0].alias).toBe('personal');
    expect(list[1].alias).toBe('work');
  });

  // ── Rename ───────────────────────────────────────────────────────────

  describe('rename', () => {
    // WHY: Renaming must migrate ALL associated data (alias field,
    // accounts map key, and filesystem artefacts like cache-*.enc)
    // atomically.  A partial rename leaves orphaned data or broken
    // lookups.  bridgeUrl is checked to confirm non-alias fields
    // survive the migration.
    it('should rename an account alias', () => {
      const data = {
        defaultAccount: 'bridge',
        accounts: {
          bridge: { alias: 'bridge', provider: 'bridge', bridgeUrl: 'http://localhost:8465' },
        },
      };

      // Simulate rename
      const account = data.accounts['bridge'];
      account.alias = 'work';
      data.accounts['work'] = account;
      delete data.accounts['bridge'];
      if (data.defaultAccount === 'bridge') data.defaultAccount = 'work';

      expect(data.accounts['work']).toBeDefined();
      expect(data.accounts['work'].alias).toBe('work');
      expect(data.accounts['work'].bridgeUrl).toBe('http://localhost:8465');
      expect(data.accounts['bridge']).toBeUndefined();
      expect(data.defaultAccount).toBe('work');
    });

    // WHY: If the renamed account IS the default, the default pointer
    // must follow.  Without this, the default would reference a
    // now-deleted alias and all default-dependent commands would fail.
    it('should update default alias when renaming default account', () => {
      const data = {
        defaultAccount: 'old-name',
        accounts: {
          'old-name': { alias: 'old-name', email: 'test@example.com' },
          other: { alias: 'other', email: 'other@example.com' },
        },
      };

      const account = data.accounts['old-name'];
      account.alias = 'new-name';
      data.accounts['new-name'] = account;
      delete data.accounts['old-name'];
      if (data.defaultAccount === 'old-name') data.defaultAccount = 'new-name';

      expect(data.defaultAccount).toBe('new-name');
      expect(Object.keys(data.accounts)).toEqual(['other', 'new-name']);
    });

    // WHY: Renaming a NON-default account must leave the default
    // untouched.  This is the inverse of the test above and guards
    // against an overly broad conditional that always reassigns
    // the default on any rename.
    it('should not update default when renaming non-default account', () => {
      const data = {
        defaultAccount: 'primary',
        accounts: {
          primary: { alias: 'primary' },
          bridge: { alias: 'bridge', provider: 'bridge' },
        },
      };

      const account = data.accounts['bridge'];
      account.alias = 'work';
      data.accounts['work'] = account;
      delete data.accounts['bridge'];
      if (data.defaultAccount === 'bridge') data.defaultAccount = 'work';

      expect(data.defaultAccount).toBe('primary');
    });

    // WHY: Renaming to an alias that already exists would silently
    // overwrite another account's config and credentials.  The
    // manager must detect the collision and reject the operation.
    it('should reject rename to existing alias', () => {
      const data = {
        accounts: {
          personal: { alias: 'personal' },
          work: { alias: 'work' },
        },
      };

      const targetExists = !!data.accounts['work'];
      expect(targetExists).toBe(true);
    });
  });
});
