/**
 * Config file schema versioning.
 *
 * Every JSON config file written by outlook-cli includes a `_schema` field
 * indicating which schema version produced it. On load we check:
 *   - Missing or older `_schema` → run migration functions to upgrade
 *   - Current `_schema` → pass through unchanged
 *   - Newer `_schema` → error (config from a newer binary)
 *
 * Migration functions are registered per config type. Each migration receives
 * the data object and returns the upgraded data with the new `_schema` value.
 */

import { createRequire } from 'module';
import { ConfigError } from './errors.js';

const require = createRequire(import.meta.url);
const versionInfo = require('../shared/version.json');

/**
 * Registry of migration functions keyed by config type, then by target schema version.
 * Example: migrations.accounts[2] upgrades accounts data from schema 1 → 2.
 */
const migrations = {};

/**
 * Register a migration function for a config type.
 * @param {string} configType - e.g. 'accounts', 'aliases'
 * @param {number} targetVersion - the schema version this migration produces
 * @param {function} migrateFn - (data) => migratedData
 */
export function registerMigration(configType, targetVersion, migrateFn) {
  if (!migrations[configType]) {
    migrations[configType] = {};
  }
  migrations[configType][targetVersion] = migrateFn;
}

/**
 * Get the current schema version for a config type from version.json.
 * Falls back to the global schemaVersion if not listed per-file.
 */
export function getCurrentSchemaVersion(configType) {
  return versionInfo.configFiles?.[configType]?.currentSchema ?? versionInfo.schemaVersion;
}

/**
 * Validate and migrate a config data object.
 *
 * @param {object} data - parsed JSON config data
 * @param {string} configType - e.g. 'accounts', 'aliases'
 * @param {string} [filePath] - file path for error messages
 * @returns {{ data: object, migrated: boolean }} the (possibly migrated) data
 * @throws {ConfigError} if the config is from a newer version
 */
export function validateSchema(data, configType, filePath) {
  const currentVersion = getCurrentSchemaVersion(configType);
  const fileVersion = data._schema ?? 0;

  if (fileVersion > currentVersion) {
    throw ConfigError.schemaVersionMismatch(
      filePath || configType,
      fileVersion,
      currentVersion
    );
  }

  if (fileVersion >= currentVersion) {
    return { data, migrated: false };
  }

  // Run migrations sequentially from fileVersion+1 to currentVersion
  let migrated = { ...data };
  const typeMigrations = migrations[configType] || {};

  for (let v = fileVersion + 1; v <= currentVersion; v++) {
    const migrateFn = typeMigrations[v];
    if (migrateFn) {
      migrated = migrateFn(migrated);
    }
    migrated._schema = v;
  }

  return { data: migrated, migrated: true };
}

/**
 * Stamp a config object with the current schema version before writing.
 *
 * @param {object} data - config data to stamp
 * @param {string} configType - e.g. 'accounts', 'aliases'
 * @returns {object} data with `_schema` set
 */
export function stampSchema(data, configType) {
  return { ...data, _schema: getCurrentSchemaVersion(configType) };
}

/**
 * Clear all registered migrations (for testing).
 */
export function resetMigrations() {
  for (const key of Object.keys(migrations)) {
    delete migrations[key];
  }
}

// Register built-in migrations

// accounts: schema 0/1 → 2 (no structural changes, just stamp)
registerMigration('accounts', 2, (data) => ({ ...data }));

// accounts: schema 2 → 3 (add mode and scopes fields to each account)
registerMigration('accounts', 3, (data) => {
  const accounts = data.accounts || {};
  for (const alias of Object.keys(accounts)) {
    if (!accounts[alias].mode) {
      accounts[alias].mode = 'full';
    }
  }
  return { ...data, accounts };
});

// aliases: schema 0/1 → 2
registerMigration('aliases', 2, (data) => ({ ...data }));
