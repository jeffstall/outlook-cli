import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { mkdirSync, rmSync, writeFileSync, readFileSync, existsSync } from 'fs';
import { join } from 'path';

// vi.hoisted runs before vi.mock factory — cannot use imports like `join` here
const testState = vi.hoisted(() => {
  const sep = process.platform === 'win32' ? '\\' : '/';
  const tempBase = process.env.TEMP || process.env.TMP || (process.platform === 'win32' ? 'C:\\Temp' : '/tmp');
  const testDir = `${tempBase}${sep}outlook-cli-upgrade-test-${Date.now()}-${Math.random().toString(36).slice(2)}`;
  return { testDir };
});

// Mock homedir so upgrade.js resolves config dir to our test directory
vi.mock('os', async () => {
  const actual = await vi.importActual('os');
  return {
    ...actual,
    homedir: () => testState.testDir,
  };
});

const { checkConfigFile, checkDatabaseSchema, migrateConfigFile, runStartupMigration, runUpgrade, formatUpgradeResults, CONFIG_FILES } = await import('../../src/node/cli/upgrade.js');
const { registerMigration, resetMigrations, getCurrentSchemaVersion } = await import('../../src/node/config-schema.js');

const CONFIG_DIR = join(testState.testDir, '.outlook-cli');

describe('upgrade – G1/G2/G3', () => {
  beforeEach(() => {
    mkdirSync(CONFIG_DIR, { recursive: true });
    // Re-register built-in migrations so validateSchema works
    resetMigrations();
    registerMigration('accounts', 2, (data) => ({ ...data }));
    registerMigration('aliases', 2, (data) => ({ ...data }));
  });

  afterEach(() => {
    try { rmSync(testState.testDir, { recursive: true, force: true }); } catch { /* best-effort */ }
  });

  // --- checkConfigFile ---

  describe('checkConfigFile', () => {
    it('returns "missing" for non-existent file', () => {
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('missing');
      expect(result.fileVersion).toBeNull();
    });

    it('returns "current" for file at current schema', () => {
      const currentVersion = getCurrentSchemaVersion('accounts');
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: currentVersion, defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('current');
      expect(result.fileVersion).toBe(currentVersion);
    });

    it('returns "needs_migration" for old schema', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 1, defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('needs_migration');
      expect(result.fileVersion).toBe(1);
    });

    it('returns "needs_migration" when _schema is missing (v0)', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('needs_migration');
      expect(result.fileVersion).toBe(0);
    });

    it('returns "too_new" for future schema version', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 99, defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('too_new');
      expect(result.fileVersion).toBe(99);
      expect(result.error).toBeDefined();
      expect(result.error.code).toBe('CONFIG_TOO_NEW');
    });

    it('returns "parse_error" for invalid JSON', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), '{not valid json!!!');
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('parse_error');
      expect(result.error).toBeDefined();
    });
  });

  // --- migrateConfigFile ---

  describe('migrateConfigFile', () => {
    it('migrates a config file and writes to disk', () => {
      const data = { _schema: 1, defaultAccount: 'work', accounts: { work: {} } };
      const filePath = join(CONFIG_DIR, 'accounts.json');
      writeFileSync(filePath, JSON.stringify(data));

      const result = migrateConfigFile('accounts.json', 'accounts', data);
      expect(result.migrated).toBe(true);
      expect(result.fromVersion).toBe(1);
      expect(result.toVersion).toBe(3);

      // Verify file was updated on disk
      const updated = JSON.parse(readFileSync(filePath, 'utf-8'));
      expect(updated._schema).toBe(3);
    });

    it('returns migrated=false when already current', () => {
      const currentVersion = getCurrentSchemaVersion('accounts');
      const data = { _schema: currentVersion, defaultAccount: null, accounts: {} };
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), JSON.stringify(data));

      const result = migrateConfigFile('accounts.json', 'accounts', data);
      expect(result.migrated).toBe(false);
    });
  });

  // --- G1: runStartupMigration ---

  describe('runStartupMigration (G1)', () => {
    it('returns empty messages when no config files exist', () => {
      const { messages, errors } = runStartupMigration();
      expect(messages).toHaveLength(0);
      expect(errors).toHaveLength(0);
    });

    it('auto-migrates old config files and returns messages', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 1, defaultAccount: null, accounts: {} }),
      );

      const { messages, errors } = runStartupMigration();
      expect(errors).toHaveLength(0);
      expect(messages.length).toBeGreaterThan(0);
      expect(messages[0]).toMatch(/Migrated accounts\.json from schema v1 → v3/);

      // Verify the file was actually migrated
      const updated = JSON.parse(readFileSync(join(CONFIG_DIR, 'accounts.json'), 'utf-8'));
      expect(updated._schema).toBe(3);
    });

    it('throws on config from newer version (G3 breaking change)', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 99, defaultAccount: null, accounts: {} }),
      );

      expect(() => runStartupMigration()).toThrow(/schema version 99/i);
    });

    it('reports parse errors without throwing', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), 'NOT JSON');

      const { messages, errors } = runStartupMigration();
      expect(errors.length).toBeGreaterThan(0);
      expect(errors[0]).toMatch(/Could not parse accounts\.json/);
    });

    it('succeeds when all configs are current', () => {
      const currentVersion = getCurrentSchemaVersion('accounts');
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: currentVersion, defaultAccount: null, accounts: {} }),
      );

      const { messages, errors } = runStartupMigration();
      expect(messages).toHaveLength(0);
      expect(errors).toHaveLength(0);
    });
  });

  // --- G2: runUpgrade ---

  describe('runUpgrade (G2)', () => {
    it('returns up_to_date when no config files exist', () => {
      const result = runUpgrade();
      expect(result.status).toBe('up_to_date');
      expect(result.exitCode).toBe(0);
      expect(result.results.length).toBeGreaterThan(0);
    });

    it('returns exitCode 0 when everything is current', () => {
      const currentVersion = getCurrentSchemaVersion('accounts');
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: currentVersion, defaultAccount: null, accounts: {} }),
      );

      const result = runUpgrade();
      expect(result.exitCode).toBe(0);
      expect(result.status).toBe('up_to_date');

      const accountsResult = result.results.find(r => r.component === 'accounts.json');
      expect(accountsResult.status).toBe('ok');
    });

    it('returns exitCode 1 when migration was performed', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 1, defaultAccount: null, accounts: {} }),
      );

      const result = runUpgrade();
      expect(result.exitCode).toBe(1);
      expect(result.status).toBe('migrated');

      const accountsResult = result.results.find(r => r.component === 'accounts.json');
      expect(accountsResult.status).toBe('fixed');
      expect(accountsResult.detail).toMatch(/v1 → v3/);
    });

    it('returns exitCode 2 when config is from newer version', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 99, defaultAccount: null, accounts: {} }),
      );

      const result = runUpgrade();
      expect(result.exitCode).toBe(2);
      expect(result.status).toBe('manual_intervention');

      const accountsResult = result.results.find(r => r.component === 'accounts.json');
      expect(accountsResult.status).toBe('error');
      expect(accountsResult.detail).toMatch(/newer than supported/);
    });

    it('returns exitCode 2 for unparseable config', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), '{{{bad json');

      const result = runUpgrade();
      expect(result.exitCode).toBe(2);
      expect(result.status).toBe('manual_intervention');
    });

    it('includes version info in results', () => {
      const result = runUpgrade();
      const versionResult = result.results.find(r => r.component === 'Version');
      expect(versionResult).toBeDefined();
      expect(versionResult.detail).toMatch(/node/);
    });
  });

  // --- G2: formatUpgradeResults ---

  describe('formatUpgradeResults', () => {
    it('formats up_to_date results', () => {
      const output = formatUpgradeResults({
        status: 'up_to_date',
        results: [{ component: 'Version', status: 'info', detail: 'v2.0.0 (node)' }],
        exitCode: 0,
      });
      expect(output).toContain('up to date');
      expect(output).toContain('v2.0.0');
    });

    it('formats migrated results', () => {
      const output = formatUpgradeResults({
        status: 'migrated',
        results: [{ component: 'accounts.json', status: 'fixed', detail: 'Migrated v1 → v2.' }],
        exitCode: 1,
      });
      expect(output).toContain('migrated');
      expect(output).toContain('🔧');
    });

    it('formats manual_intervention results', () => {
      const output = formatUpgradeResults({
        status: 'manual_intervention',
        results: [{ component: 'accounts.json', status: 'error', detail: 'Schema too new.' }],
        exitCode: 2,
      });
      expect(output).toContain('manual intervention');
      expect(output).toContain('❌');
    });
  });

  // --- G3: Breaking change detection ---

  describe('breaking change detection (G3)', () => {
    it('detects config with unknown future schema version', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 50, defaultAccount: null, accounts: {} }),
      );

      const status = checkConfigFile('accounts.json', 'accounts');
      expect(status.status).toBe('too_new');
      expect(status.error.code).toBe('CONFIG_TOO_NEW');
      expect(status.error.suggestedAction).toMatch(/upgrade/i);
    });

    it('startup migration throws with actionable error for too-new config', () => {
      writeFileSync(
        join(CONFIG_DIR, 'aliases.json'),
        JSON.stringify({ _schema: 100 }),
      );

      try {
        runStartupMigration();
        expect.unreachable('should have thrown');
      } catch (err) {
        expect(err.code).toBe('CONFIG_TOO_NEW');
        expect(err.message).toMatch(/schema version 100/);
        expect(err.suggestedAction).toMatch(/upgrade/i);
      }
    });

    it('upgrade command reports too-new config without throwing', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 99 }),
      );

      // runUpgrade catches and reports rather than throwing
      const result = runUpgrade();
      expect(result.exitCode).toBe(2);
      const item = result.results.find(r => r.component === 'accounts.json');
      expect(item.status).toBe('error');
      expect(item.detail).toMatch(/newer than supported/);
    });
  });
});
