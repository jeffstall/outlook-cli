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

  // --- getCurrentSchemaVersion ---

  it('returns the schema version for a known config type', () => {
    const v = getCurrentSchemaVersion('accounts');
    expect(v).toBe(3);
  });

  it('falls back to global schemaVersion for unknown types', () => {
    const v = getCurrentSchemaVersion('unknownType');
    expect(v).toBe(2);
  });

  // --- validateSchema: current version ---

  it('passes through data when _schema matches current version', () => {
    const data = { _schema: 3, defaultAccount: null, accounts: {} };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(false);
    expect(result.data).toEqual(data);
  });

  // --- validateSchema: missing/old schema ---

  it('migrates data when _schema is missing (treated as 0)', () => {
    const data = { defaultAccount: 'work', accounts: { work: {} } };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(true);
    expect(result.data._schema).toBe(3);
    expect(result.data.defaultAccount).toBe('work');
    // Migration v3 should have added mode: 'full' to the account
    expect(result.data.accounts.work.mode).toBe('full');
  });

  it('migrates data when _schema is older than current', () => {
    const data = { _schema: 1, defaultAccount: null, accounts: {} };
    const result = validateSchema(data, 'accounts', 'accounts.json');
    expect(result.migrated).toBe(true);
    expect(result.data._schema).toBe(3);
  });

  // --- validateSchema: newer schema ---

  it('throws ConfigError when _schema is newer than current', () => {
    const data = { _schema: 99, defaultAccount: null, accounts: {} };
    expect(() => validateSchema(data, 'accounts', 'accounts.json')).toThrow(
      /schema version 99/i
    );
  });

  it('thrown error has code CONFIG_TOO_NEW', () => {
    const data = { _schema: 99 };
    try {
      validateSchema(data, 'accounts', 'accounts.json');
      expect.unreachable('should have thrown');
    } catch (err) {
      expect(err.code).toBe('CONFIG_TOO_NEW');
    }
  });

  // --- stampSchema ---

  it('stamps _schema on config data', () => {
    const data = { defaultAccount: null, accounts: {} };
    const stamped = stampSchema(data, 'accounts');
    expect(stamped._schema).toBe(3);
    expect(stamped.defaultAccount).toBeNull();
  });

  it('overwrites existing _schema with current version', () => {
    const data = { _schema: 1, defaultAccount: null };
    const stamped = stampSchema(data, 'accounts');
    expect(stamped._schema).toBe(3);
  });

  // --- registerMigration / custom migrations ---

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

  it('does not mutate original data object', () => {
    const original = { defaultAccount: 'x', accounts: {} };
    const result = validateSchema(original, 'accounts', 'accounts.json');
    expect(original._schema).toBeUndefined();
    expect(result.data._schema).toBe(3);
  });
});
