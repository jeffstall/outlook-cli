/**
 * config-schema.test.js — versioned JSON config file schema validation
 *
 * PURPOSE:
 *   Verifies that config-schema.js correctly manages schema versions for
 *   the CLI's persistent JSON files (accounts.json, aliases.json,
 *   config.json). These files live in ~/.outlook-cli/ and may be created
 *   by older or newer CLI versions, so robust version-gating and
 *   automatic migration are essential for safe upgrades.
 *
 * WHAT'S TESTED:
 *   - getCurrentSchemaVersion: type-specific vs. global fallback lookup
 *   - validateSchema: passthrough at current version, auto-migration from
 *     missing/old _schema, and rejection of too-new schema versions
 *   - stampSchema: writing the current version onto config objects
 *   - registerMigration: ordered execution, sparse (skipped-version)
 *     migrations, and immutability of the original data
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/config-schema.test.js
 *   — Failures in migration ordering → check registerMigration registry
 *   — CONFIG_TOO_NEW errors → compare _schema value vs. getCurrentSchemaVersion
 *
 * RELATED FILES:
 *   - src/node/config-schema.js          (module under test)
 *   - src/node/cli/upgrade.js            (uses validateSchema for `upgrade`)
 *   - src/node/accounts/manager.js       (reads accounts.json with schema
 *                                         validation on every load)
 */

import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import {
  validateSchema,
  stampSchema,
  getCurrentSchemaVersion,
  registerMigration,
  resetMigrations,
} from '../../src/node/config-schema.js';

describe('config-schema – schema versioning (A3)', () => {
  beforeEach(() => {
    resetMigrations();

    // Re-register the built-in accounts migrations for tests that need them
    registerMigration('accounts', 2, (data) => ({ ...data }));
    registerMigration('accounts', 3, (data) => {
      const accounts = data.accounts || {};
      for (const alias of Object.keys(accounts)) {
        if (!accounts[alias].mode) {
          accounts[alias].mode = 'full';
        }
      }
      return { ...data, accounts };
    });
  });

  // ── getCurrentSchemaVersion ────────────────────────────────────────

  // WHY: accounts.json has its own version track (v3) distinct from the
  // global default. Callers must get the right ceiling for migration.
  it('returns the schema version for a known config type', () => {
    const v = getCurrentSchemaVersion('accounts');
    expect(v).toBe(3);
  });

  // WHY: Config types without a dedicated version (e.g. future files)
  // must still get a valid version ceiling — the global fallback.
  it('falls back to global schemaVersion for unknown types', () => {
    const v = getCurrentSchemaVersion('unknownType');
    expect(v).toBe(2);
  });

  // ── validateSchema: current version ─────────────────────────────────

  // WHY: The happy path — when the file is already at the current schema
  // version, no migration should run and the data must pass through
  // unchanged. Regressions here cause needless file rewrites on every load.
  it('passes through data when _schema matches current version', () => {
    const data = { _schema: 3, defaultAccount: null, accounts: {} };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(false);
    expect(result.data).toEqual(data);
  });

  // ── validateSchema: missing/old schema ──────────────────────────────

  // WHY: Files created before schema versioning existed have no _schema
  // key. Treating missing as version 0 lets every migration run, which
  // is the safest upgrade path for legacy installs.
  it('migrates data when _schema is missing (treated as 0)', () => {
    const data = { defaultAccount: 'work', accounts: { work: {} } };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(true);
    expect(result.data._schema).toBe(3);
    expect(result.data.defaultAccount).toBe('work');

    // Migration v3 should have added mode: 'full' to the account
    expect(result.data.accounts.work.mode).toBe('full');
  });

  // WHY: Confirms incremental upgrade — a file at v1 must run v2 and v3
  // migrations sequentially to reach the current version.
  it('migrates data when _schema is older than current', () => {
    const data = { _schema: 1, defaultAccount: null, accounts: {} };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(true);
    expect(result.data._schema).toBe(3);
  });

  // ── validateSchema: newer schema ────────────────────────────────────

  // WHY: If a file was written by a newer CLI version, the current CLI
  // cannot safely interpret it. Throwing prevents silent data corruption
  // and tells the user to upgrade.
  it('throws ConfigError when _schema is newer than current', () => {
    const data = { _schema: 99, defaultAccount: null, accounts: {} };
    expect(() => validateSchema(data, 'accounts', 'accounts.json')).toThrow(
      /schema version 99/i
    );
  });

  // WHY: Callers (e.g. AccountManager) catch by error code, not message
  // text. CONFIG_TOO_NEW must be stable so programmatic handling works.
  it('thrown error has code CONFIG_TOO_NEW', () => {
    const data = { _schema: 99 };
    try {
      validateSchema(data, 'accounts', 'accounts.json');
      expect.unreachable('should have thrown');
    } catch (err) {
      expect(err.code).toBe('CONFIG_TOO_NEW');
    }
  });

  // ── stampSchema ─────────────────────────────────────────────────────

  // WHY: After building a new config object in memory, stampSchema must
  // embed the current version so the file round-trips without migration.
  it('stamps _schema on config data', () => {
    const data = { defaultAccount: null, accounts: {} };
    const stamped = stampSchema(data, 'accounts');
    expect(stamped._schema).toBe(3);
    expect(stamped.defaultAccount).toBeNull();
  });

  // WHY: Re-saving an old file must update the stamp to the current
  // version, not preserve the stale one.
  it('overwrites existing _schema with current version', () => {
    const data = { _schema: 1, defaultAccount: null };
    const stamped = stampSchema(data, 'accounts');
    expect(stamped._schema).toBe(3);
  });

  // ── registerMigration / custom migrations ───────────────────────────

  // WHY: Migrations must execute in version order (v1 → v2) so each
  // step can rely on the shape produced by the previous one. Out-of-order
  // execution would silently corrupt data.
  it('runs custom migration functions in order', () => {
    resetMigrations();
    registerMigration('testType', 1, (d) => ({ ...d, step1: true }));
    registerMigration('testType', 2, (d) => ({ ...d, step2: true }));

    const data = { _schema: 0, foo: 'bar' };

    // getCurrentSchemaVersion will return 2 (global fallback)
    const result = validateSchema(data, 'testType', 'test.json');
    expect(result.migrated).toBe(true);
    expect(result.data.step1).toBe(true);
    expect(result.data.step2).toBe(true);
    expect(result.data._schema).toBe(2);
    expect(result.data.foo).toBe('bar');
  });

  // WHY: Not every version bump requires a migration (e.g. a new
  // optional field with a runtime default). The engine must skip gaps
  // without failing.
  it('handles missing migration for intermediate version', () => {
    resetMigrations();

    // Only register migration for v2, skip v1
    registerMigration('sparse', 2, (d) => ({ ...d, upgraded: true }));

    const data = { _schema: 0 };
    const result = validateSchema(data, 'sparse', 'sparse.json');
    expect(result.migrated).toBe(true);
    expect(result.data._schema).toBe(2);
    expect(result.data.upgraded).toBe(true);
  });

  // WHY: validateSchema is called on the in-memory object the caller
  // still holds. Mutating it would cause subtle bugs if the caller
  // continues using the original reference after a failed save.
  it('does not mutate original data object', () => {
    const original = { defaultAccount: 'x', accounts: {} };
    const result = validateSchema(original, 'accounts', 'accounts.json');
    expect(original._schema).toBeUndefined();
    expect(result.data._schema).toBe(3);
  });
});
