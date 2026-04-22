/**
 * PURPOSE: Validates the `outlook-cli upgrade` command — the schema migration
 *          system that keeps config files (accounts.json, aliases.json) in sync
 *          with the running CLI version.
 *
 * WHAT'S TESTED:
 *   - checkConfigFile: classifies each config file as missing / current /
 *     needs_migration / too_new / parse_error
 *   - migrateConfigFile: applies registered migrations and persists the result
 *   - G1 runStartupMigration: transparent auto-upgrade on every CLI launch
 *   - G2 runUpgrade: explicit `upgrade` command with exit-code contract
 *     (0 = up_to_date, 1 = migrated, 2 = manual_intervention)
 *   - G3 Breaking-change detection: CONFIG_TOO_NEW with suggestedAction so
 *     users know to install a newer CLI when config is from the future
 *   - formatUpgradeResults: human-readable output with emoji indicators
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/upgrade.test.js          # run this file
 *   npx vitest run -t "returns needs_migration"       # single test by name
 *   Each test creates a unique temp dir and tears it down in afterEach.
 *   If a test fails, inspect the written JSON in CONFIG_DIR before cleanup.
 *
 * RELATED FILES:
 *   - src/node/cli/upgrade.js        (module under test)
 *   - src/node/config-schema.js      (validateSchema, registerMigration)
 *   - ~/.outlook-cli/accounts.json   (config file checked/migrated at runtime)
 *   - ~/.outlook-cli/aliases.json    (config file checked/migrated at runtime)
 */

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

  // ── checkConfigFile ───────────────────────────────────────────────────

  describe('checkConfigFile', () => {
    // Missing config is the fresh-install case — upgrade must treat it as
    // a no-op rather than an error so first-run doesn't scare users.
    it('returns "missing" for non-existent file', () => {
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('missing');
      expect(result.fileVersion).toBeNull();
    });

    // Happy path — file at the current schema version should be left alone.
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

    // Core migration trigger — an explicit old _schema value means the file
    // was written by an earlier CLI version and needs upgrading.
    it('returns "needs_migration" for old schema', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 1, defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('needs_migration');
      expect(result.fileVersion).toBe(1);
    });

    // Pre-schema files (v1.x era) have no _schema key at all. They must be
    // treated as version 0 so the full migration chain runs.
    it('returns "needs_migration" when _schema is missing (v0)', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ defaultAccount: null, accounts: {} }),
      );
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('needs_migration');
      expect(result.fileVersion).toBe(0);
    });

    // G3 breaking change — a config from a *newer* CLI cannot be safely
    // downgraded. Must surface CONFIG_TOO_NEW so callers can advise the user.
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

    // Corrupt JSON must not crash the CLI — graceful degradation so the user
    // can manually fix or delete the file.
    it('returns "parse_error" for invalid JSON', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), '{not valid json!!!');
      const result = checkConfigFile('accounts.json', 'accounts');
      expect(result.status).toBe('parse_error');
      expect(result.error).toBeDefined();
    });
  });

  // ── migrateConfigFile ─────────────────────────────────────────────────

  describe('migrateConfigFile', () => {
    // Verifies the full write-through path: migration transforms the data,
    // bumps _schema, AND persists the result so the file is ready next launch.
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

    // Idempotency guard — re-running migration on an already-current file
    // must be a no-op to avoid unnecessary disk writes.
    it('returns migrated=false when already current', () => {
      const currentVersion = getCurrentSchemaVersion('accounts');
      const data = { _schema: currentVersion, defaultAccount: null, accounts: {} };
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), JSON.stringify(data));

      const result = migrateConfigFile('accounts.json', 'accounts', data);
      expect(result.migrated).toBe(false);
    });
  });

  // ── G1: runStartupMigration ──────────────────────────────────────────

  describe('runStartupMigration (G1)', () => {
    // Fresh install or wiped config dir — startup must silently succeed
    // so new users aren't greeted with migration noise.
    it('returns empty messages when no config files exist', () => {
      const { messages, errors } = runStartupMigration();
      expect(messages).toHaveLength(0);
      expect(errors).toHaveLength(0);
    });

    // Core G1 contract: CLI auto-migrates transparently on launch and tells
    // the user what happened via returned messages (shown in stderr).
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

    // G3 integration: startup MUST throw for too-new configs because running
    // with an incompatible schema would silently corrupt data.
    it('throws on config from newer version (G3 breaking change)', () => {
      writeFileSync(
        join(CONFIG_DIR, 'accounts.json'),
        JSON.stringify({ _schema: 99, defaultAccount: null, accounts: {} }),
      );

      expect(() => runStartupMigration()).toThrow(/schema version 99/i);
    });

    // Parse errors are non-fatal at startup — report them so the user knows,
    // but don't block the entire CLI over one bad file.
    it('reports parse errors without throwing', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), 'NOT JSON');

      const { messages, errors } = runStartupMigration();
      expect(errors.length).toBeGreaterThan(0);
      expect(errors[0]).toMatch(/Could not parse accounts\.json/);
    });

    // Steady-state case — when everything is already current, startup must
    // produce zero output so it stays invisible in normal operation.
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

  // ── G2: runUpgrade ───────────────────────────────────────────────────

  describe('runUpgrade (G2)', () => {
    // exitCode 0 for missing configs — treat fresh install as "nothing to do"
    // so scripted `upgrade && deploy` pipelines pass cleanly.
    it('returns up_to_date when no config files exist', () => {
      const result = runUpgrade();
      expect(result.status).toBe('up_to_date');
      expect(result.exitCode).toBe(0);
      expect(result.results.length).toBeGreaterThan(0);
    });

    // Confirms the per-component detail so callers (and humans) can see
    // exactly which file was checked and its status.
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

    // exitCode 1 = "I fixed something" — lets scripts distinguish between
    // "nothing happened" (0) and "migration ran successfully" (1).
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

    // exitCode 2 = unrecoverable — the upgrade command must NOT throw so
    // callers can inspect results programmatically.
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

    // Corrupt JSON also gets exitCode 2 — user must fix manually, same as
    // too-new config.
    it('returns exitCode 2 for unparseable config', () => {
      writeFileSync(join(CONFIG_DIR, 'accounts.json'), '{{{bad json');

      const result = runUpgrade();
      expect(result.exitCode).toBe(2);
      expect(result.status).toBe('manual_intervention');
    });

    // Every upgrade result must include the CLI version and runtime so users
    // can report it in bug reports.
    it('includes version info in results', () => {
      const result = runUpgrade();
      const versionResult = result.results.find(r => r.component === 'Version');
      expect(versionResult).toBeDefined();
      expect(versionResult.detail).toMatch(/node/);
    });
  });

  // ── G2: formatUpgradeResults ─────────────────────────────────────────

  describe('formatUpgradeResults', () => {
    // Verifies the human-readable summary for the all-clear case.
    it('formats up_to_date results', () => {
      const output = formatUpgradeResults({
        status: 'up_to_date',
        results: [{ component: 'Version', status: 'info', detail: 'v2.0.0 (node)' }],
        exitCode: 0,
      });
      expect(output).toContain('up to date');
      expect(output).toContain('v2.0.0');
    });

    // 🔧 emoji signals "auto-fixed" — users scanning terminal output can
    // quickly spot that something was changed on their behalf.
    it('formats migrated results', () => {
      const output = formatUpgradeResults({
        status: 'migrated',
        results: [{ component: 'accounts.json', status: 'fixed', detail: 'Migrated v1 → v2.' }],
        exitCode: 1,
      });
      expect(output).toContain('migrated');
      expect(output).toContain('🔧');
    });

    // ❌ emoji signals "needs your attention" — critical for the user to
    // notice that manual steps are required.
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

  // ── G3: Breaking change detection ────────────────────────────────────

  describe('breaking change detection (G3)', () => {
    // CONFIG_TOO_NEW must carry a suggestedAction so every consumer (startup,
    // upgrade command, error messages) can tell the user exactly what to do.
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

    // Startup path must throw (not just warn) for too-new configs because
    // silently proceeding could overwrite newer-format data with old-format
    // writes, causing data loss.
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

    // Contrast with startup: the explicit `upgrade` command must NOT throw
    // so it can report ALL issues at once (multiple files may each have
    // different problems).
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
