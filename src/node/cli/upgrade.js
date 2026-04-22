/**
 * Upgrade command and startup migration for outlook-cli.
 *
 * G1: Auto-migration on startup — runs before any command to ensure config
 *     files and database are at the current schema version.
 * G2: `outlook-cli upgrade` command — explicit upgrade with detailed output.
 * G3: Breaking change detection — blocks execution if config/db is from a
 *     newer version that this binary can't handle.
 *
 * Exit codes for the upgrade command:
 *   0 = everything up to date
 *   1 = issues found and auto-fixed
 *   2 = issues requiring manual intervention
 */

import { existsSync, readFileSync, writeFileSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';
import { createRequire } from 'module';
import { validateSchema, getCurrentSchemaVersion } from '../config-schema.js';
import { CURRENT_SCHEMA_VERSION as DB_SCHEMA_VERSION } from '../db/database.js';
import { versionInfo, checkStaleness } from '../version.js';
import { ConfigError, VersionError } from '../errors.js';

const require = createRequire(import.meta.url);

/** Resolve config dir lazily so tests can override HOME before first call. */
function getConfigDir() {
  return join(homedir(), '.outlook-cli');
}

function getVersionFile() {
  return join(getConfigDir(), '.last-version.json');
}

/**
 * Config files that may need migration, keyed by config type.
 * Each entry has the filename and the config type used in config-schema.js.
 */
const CONFIG_FILES = [
  { filename: 'accounts.json', configType: 'accounts' },
  { filename: 'aliases.json', configType: 'aliases' },
  { filename: 'watch-config.json', configType: 'watchConfig' },
];

/**
 * Check a single config file's schema and return status info.
 * @returns {{ file, status, fileVersion, currentVersion, error? }}
 */
function checkConfigFile(filename, configType) {
  const filePath = join(getConfigDir(), filename);
  const currentVersion = getCurrentSchemaVersion(configType);

  if (!existsSync(filePath)) {
    return { file: filename, configType, status: 'missing', fileVersion: null, currentVersion };
  }

  let data;
  try {
    data = JSON.parse(readFileSync(filePath, 'utf-8'));
  } catch (err) {
    return { file: filename, configType, status: 'parse_error', fileVersion: null, currentVersion, error: err };
  }

  const fileVersion = data._schema ?? 0;

  if (fileVersion > currentVersion) {
    return {
      file: filename,
      configType,
      status: 'too_new',
      fileVersion,
      currentVersion,
      error: ConfigError.schemaVersionMismatch(filePath, fileVersion, currentVersion),
    };
  }

  if (fileVersion < currentVersion) {
    return { file: filename, configType, status: 'needs_migration', fileVersion, currentVersion, data };
  }

  return { file: filename, configType, status: 'current', fileVersion, currentVersion };
}

/**
 * Check database schema version without opening/migrating the database.
 * Reads the schema_version table to determine version.
 * @returns {{ status, dbVersion, currentVersion, error? }}
 */
function checkDatabaseSchema() {
  const dbPath = join(getConfigDir(), 'outlook-cli.db');
  const currentVersion = DB_SCHEMA_VERSION;

  if (!existsSync(dbPath)) {
    return { status: 'missing', dbVersion: null, currentVersion };
  }

  try {
    // Use dynamic import to avoid pulling in better-sqlite3 at module load
    const Database = require('better-sqlite3');
    const db = new Database(dbPath, { readonly: true });
    try {
      const row = db.prepare('SELECT MAX(version) as v FROM schema_version').get();
      const dbVersion = row?.v || 0;

      if (dbVersion > currentVersion) {
        return {
          status: 'too_new',
          dbVersion,
          currentVersion,
          error: new VersionError(
            `Your outlook-cli.db has schema v${dbVersion} but this binary supports up to v${currentVersion}. Please upgrade.`,
            {
              code: 'VERSION_DB_TOO_NEW',
              suggestedAction: 'Upgrade your outlook-cli binary to the latest version.',
            }
          ),
        };
      }

      if (dbVersion < currentVersion) {
        return { status: 'needs_migration', dbVersion, currentVersion };
      }

      return { status: 'current', dbVersion, currentVersion };
    } finally {
      db.close();
    }
  } catch (err) {
    // Table might not exist yet (fresh db) — that's a migration need
    if (err.message?.includes('no such table')) {
      return { status: 'needs_migration', dbVersion: 0, currentVersion };
    }
    return { status: 'error', dbVersion: null, currentVersion, error: err };
  }
}

/**
 * Migrate a single config file to the current schema version.
 * @returns {{ migrated: boolean, fromVersion: number, toVersion: number }}
 */
function migrateConfigFile(filename, configType, data) {
  const filePath = join(getConfigDir(), filename);
  const fromVersion = data._schema ?? 0;
  const { data: migrated, migrated: didMigrate } = validateSchema(data, configType, filePath);

  if (didMigrate) {
    writeFileSync(filePath, JSON.stringify(migrated, null, 2), 'utf-8');
  }

  return {
    migrated: didMigrate,
    fromVersion,
    toVersion: migrated._schema,
  };
}

/**
 * G1: Run startup migration checks. Called before any command.
 *
 * - Checks all config files and database schema
 * - Auto-migrates what it can
 * - Throws on breaking changes (config/db from newer version)
 * - Returns brief messages for the caller to display
 *
 * @param {object} [opts] - { verbose: boolean }
 * @returns {{ messages: string[], errors: string[] }}
 */
export function runStartupMigration(opts = {}) {
  const messages = [];
  const errors = [];

  // Check and auto-migrate config files
  for (const { filename, configType } of CONFIG_FILES) {
    const status = checkConfigFile(filename, configType);

    if (status.status === 'too_new') {
      // G3: Breaking change — config from newer version
      throw status.error;
    }

    if (status.status === 'needs_migration') {
      try {
        const result = migrateConfigFile(filename, configType, status.data);
        if (result.migrated) {
          messages.push(
            `Migrated ${filename} from schema v${result.fromVersion} → v${result.toVersion}`
          );
        }
      } catch (err) {
        errors.push(
          `Failed to migrate ${filename}: ${err.message}. ` +
          `Try running \`outlook-cli upgrade\` or delete ${filename} and reconfigure.`
        );
      }
    }

    if (status.status === 'parse_error') {
      errors.push(
        `Could not parse ${filename}: ${status.error?.message || 'invalid JSON'}. ` +
        `Fix the syntax or delete the file and reconfigure.`
      );
    }
  }

  // G3: Check database schema for breaking changes
  const dbStatus = checkDatabaseSchema();
  if (dbStatus.status === 'too_new') {
    throw dbStatus.error;
  }

  // Database migration happens automatically when getDatabase() is called,
  // so we just note if it will need migration
  if (dbStatus.status === 'needs_migration' && opts.verbose) {
    messages.push(
      `Database will migrate from schema v${dbStatus.dbVersion} → v${dbStatus.currentVersion}`
    );
  }

  return { messages, errors };
}

/**
 * G2: Full upgrade check and migration.
 * Returns detailed results for the upgrade command.
 *
 * @returns {{ status: 'up_to_date' | 'migrated' | 'manual_intervention',
 *             results: Array<{component, status, detail}>,
 *             exitCode: number }}
 */
export function runUpgrade() {
  const results = [];
  let hasFixed = false;
  let needsManual = false;

  // Version info
  const staleness = checkStaleness();
  results.push({
    component: 'Version',
    status: 'info',
    detail: `v${versionInfo.version} (node), schema v${versionInfo.schemaVersion}`,
  });

  if (staleness.stale) {
    results.push({
      component: 'Version staleness',
      status: 'warn',
      detail: staleness.warnings.join(' '),
    });
  }

  // Last version file
  if (existsSync(getVersionFile())) {
    try {
      const lastVersion = JSON.parse(readFileSync(getVersionFile(), 'utf-8'));
      results.push({
        component: 'Last version',
        status: 'info',
        detail: `v${lastVersion.version} (${lastVersion.runtime}), last run: ${lastVersion.updatedAt || 'unknown'}`,
      });
    } catch {
      results.push({
        component: 'Last version file',
        status: 'warn',
        detail: 'Could not read .last-version.json — will be recreated on next run.',
      });
    }
  } else {
    results.push({
      component: 'Last version file',
      status: 'info',
      detail: 'No previous version recorded (first run).',
    });
  }

  // Config files
  for (const { filename, configType } of CONFIG_FILES) {
    const status = checkConfigFile(filename, configType);

    switch (status.status) {
      case 'missing':
        results.push({
          component: filename,
          status: 'skip',
          detail: 'File does not exist (will be created when needed).',
        });
        break;

      case 'current':
        results.push({
          component: filename,
          status: 'ok',
          detail: `Schema v${status.fileVersion} — up to date.`,
        });
        break;

      case 'too_new':
        results.push({
          component: filename,
          status: 'error',
          detail: `Schema v${status.fileVersion} is newer than supported v${status.currentVersion}. Please upgrade your binary.`,
        });
        needsManual = true;
        break;

      case 'needs_migration':
        try {
          const result = migrateConfigFile(filename, configType, status.data);
          results.push({
            component: filename,
            status: 'fixed',
            detail: `Migrated schema v${result.fromVersion} → v${result.toVersion}.`,
          });
          hasFixed = true;
        } catch (err) {
          results.push({
            component: filename,
            status: 'error',
            detail: `Migration failed: ${err.message}`,
          });
          needsManual = true;
        }
        break;

      case 'parse_error':
        results.push({
          component: filename,
          status: 'error',
          detail: `Parse error: ${status.error?.message || 'invalid JSON'}. Delete the file and reconfigure.`,
        });
        needsManual = true;
        break;
    }
  }

  // Database
  const dbStatus = checkDatabaseSchema();

  switch (dbStatus.status) {
    case 'missing':
      results.push({
        component: 'outlook-cli.db',
        status: 'skip',
        detail: 'Database does not exist (will be created on first use).',
      });
      break;

    case 'current':
      results.push({
        component: 'outlook-cli.db',
        status: 'ok',
        detail: `Schema v${dbStatus.dbVersion} — up to date.`,
      });
      break;

    case 'too_new':
      results.push({
        component: 'outlook-cli.db',
        status: 'error',
        detail: `Schema v${dbStatus.dbVersion} is newer than supported v${dbStatus.currentVersion}. Data may be corrupted if you continue. Please upgrade.`,
      });
      needsManual = true;
      break;

    case 'needs_migration':

      // Trigger database migration by importing and calling getDatabase
      try {
        const { getDatabase, closeDatabase } = require('../db/database.js');

        // getDatabase() runs migrations automatically
        getDatabase();
        closeDatabase();
        results.push({
          component: 'outlook-cli.db',
          status: 'fixed',
          detail: `Migrated schema v${dbStatus.dbVersion} → v${dbStatus.currentVersion}.`,
        });
        hasFixed = true;
      } catch (err) {
        results.push({
          component: 'outlook-cli.db',
          status: 'error',
          detail: `Migration failed: ${err.message}`,
        });
        needsManual = true;
      }
      break;

    case 'error':
      results.push({
        component: 'outlook-cli.db',
        status: 'error',
        detail: `Could not check database: ${dbStatus.error?.message}`,
      });
      needsManual = true;
      break;
  }

  const exitCode = needsManual ? 2 : hasFixed ? 1 : 0;
  const overallStatus = needsManual ? 'manual_intervention' : hasFixed ? 'migrated' : 'up_to_date';

  return { status: overallStatus, results, exitCode };
}

/**
 * Format upgrade results for terminal display.
 */
export function formatUpgradeResults({ status, results, exitCode }) {
  const lines = [];
  lines.push('');
  lines.push('  outlook-cli upgrade');
  lines.push('  ────────────────────────────────────────────');

  const icons = {
    ok: '✅',
    info: 'ℹ️',
    skip: '⏭️',
    fixed: '🔧',
    warn: '⚠️',
    error: '❌',
  };

  for (const r of results) {
    const icon = icons[r.status] || '•';
    lines.push(`  ${icon} ${r.component}: ${r.detail}`);
  }

  lines.push('');

  if (status === 'up_to_date') {
    lines.push('  ✅ Everything is up to date.');
  } else if (status === 'migrated') {
    lines.push('  🔧 Some items were migrated. Review the changes above.');
  } else {
    lines.push('  ❌ Some issues need manual intervention. See errors above.');
  }

  lines.push('');
  return lines.join('\n');
}

/**
 * Register the upgrade command on the CLI program.
 */
export function registerUpgradeCommand(program) {
  program
    .command('upgrade')
    .description('Check and upgrade config files and database to current schema')
    .action(async () => {
      const globalOpts = program.opts();
      const upgradeResult = runUpgrade();

      if (globalOpts.json || globalOpts.format === 'json') {
        console.log(JSON.stringify(upgradeResult, null, 2));
      } else {
        console.log(formatUpgradeResults(upgradeResult));
      }

      process.exitCode = upgradeResult.exitCode;
    });
}

// Exported for testing
export { checkConfigFile, checkDatabaseSchema, migrateConfigFile, CONFIG_FILES };
