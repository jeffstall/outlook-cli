/**
 * Multi-account registry — manages Azure AD app registrations and account metadata.
 *
 * CONFIG DIRECTORY STRUCTURE (~/.outlook-cli/):
 *   accounts.json   — account registry (this module)
 *   aliases.json    — contact aliases (see contacts/aliases.js)
 *   config.json     — global config overrides (see config.js)
 *   msal-cache-*.json — per-account MSAL token caches (managed by auth/msal-client.js)
 *
 * ACCOUNTS.JSON FORMAT:
 *   {
 *     "defaultAccount": "work",           // alias of the default account
 *     "accounts": {
 *       "work": {
 *         "alias": "work",
 *         "email": "user@company.com",    // populated after first login
 *         "tenantId": "common",           // Azure AD tenant or "common"
 *         "clientId": "xxxxxxxx-...",     // Azure app registration client ID
 *         "homeAccountId": "..."          // MSAL home account ID for token lookup
 *       }
 *     }
 *   }
 *
 * SINGLETON PATTERN: AccountManager uses a module-level singleton (_instance)
 * because multiple CLI commands in the same process need a consistent view of
 * account state, and re-reading the file for every operation is wasteful.
 * The singleton is created lazily on first access via getAccountManager().
 * resetAccountManager() exists solely for test isolation.
 *
 * C# PORT NOTE: Use a static Lazy<AccountManager> or a DI singleton registration.
 */

import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';
import { validateSchema, stampSchema } from '../config-schema.js';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const ACCOUNTS_FILE = join(CONFIG_DIR, 'accounts.json');

/** Module-level singleton instance — see getAccountManager(). */
let _instance = null;

function ensureConfigDir() {
  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true });
  }
}

/**
 * Load accounts.json from disk. Returns a blank registry on missing or corrupted file.
 * Validates and migrates the schema version on load.
 */
function loadAccounts() {
  ensureConfigDir();
  if (!existsSync(ACCOUNTS_FILE)) {
    return { defaultAccount: null, accounts: {}, _schema: 0 };
  }
  try {
    const raw = JSON.parse(readFileSync(ACCOUNTS_FILE, 'utf-8'));
    const { data, migrated } = validateSchema(raw, 'accounts', ACCOUNTS_FILE);
    if (migrated) {
      // Persist the migrated data so we don't re-migrate next time
      writeFileSync(ACCOUNTS_FILE, JSON.stringify(data, null, 2), 'utf-8');
    }
    return data;
  } catch (err) {
    // Re-throw schema errors (ConfigError) so the user sees them
    if (err?.code === 'CONFIG_TOO_NEW') {
      throw err;
    }
    return { defaultAccount: null, accounts: {} };
  }
}

function saveAccounts(data) {
  ensureConfigDir();
  const stamped = stampSchema(data, 'accounts');
  writeFileSync(ACCOUNTS_FILE, JSON.stringify(stamped, null, 2), 'utf-8');
}

class AccountManager {
  constructor() {
    this.data = loadAccounts();
  }

  /** Re-read accounts.json from disk (useful if edited externally). */
  reload() {
    this.data = loadAccounts();
  }

  save() {
    saveAccounts(this.data);
  }

  getAccount(alias) {
    return this.data.accounts[alias] || null;
  }

  /**
   * Add or update an account. Merges new info with existing data so partial
   * updates (e.g., just changing tenantId) don't wipe other fields.
   * Auto-promotes the first account added to be the default.
   */
  upsertAccount(alias, info) {
    this.data.accounts[alias] = {
      ...this.data.accounts[alias],
      ...info,
      alias,
    };

    // Set default if this is the first account
    if (!this.data.defaultAccount) {
      this.data.defaultAccount = alias;
    }
    this.save();
  }

  /**
   * Remove an account. If the removed account was the default, the first
   * remaining account becomes the new default (arbitrary but predictable).
   */
  removeAccount(alias) {
    delete this.data.accounts[alias];
    if (this.data.defaultAccount === alias) {
      const remaining = Object.keys(this.data.accounts);
      this.data.defaultAccount = remaining.length > 0 ? remaining[0] : null;
    }
    this.save();
  }

  /**
   * Rename an account alias. Moves all config data to the new key.
   * Updates the default alias if the renamed account was the default.
   */
  renameAccount(oldAlias, newAlias) {
    if (!this.data.accounts[oldAlias]) {
      throw new Error(`Account "${oldAlias}" not found.`);
    }
    if (this.data.accounts[newAlias]) {
      throw new Error(`Account "${newAlias}" already exists.`);
    }

    const account = this.data.accounts[oldAlias];
    account.alias = newAlias;
    this.data.accounts[newAlias] = account;
    delete this.data.accounts[oldAlias];

    if (this.data.defaultAccount === oldAlias) {
      this.data.defaultAccount = newAlias;
    }
    this.save();
  }

  listAccounts() {
    return Object.entries(this.data.accounts).map(([alias, info]) => ({
      alias,
      ...info,
    }));
  }

  getDefaultAlias() {
    return this.data.defaultAccount;
  }

  setDefault(alias) {
    if (!this.data.accounts[alias]) {
      throw new Error(`Account "${alias}" not found`);
    }
    this.data.defaultAccount = alias;
    this.save();
  }

  getConfigDir() {
    return CONFIG_DIR;
  }

  /**
   * Check if an account is configured as read-only.
   * Read-only accounts cannot perform write operations (send, draft, move, delete, etc.).
   */
  isReadOnly(alias) {
    const account = this.getAccount(alias);
    return account?.mode === 'read-only';
  }

  /**
   * Get the MSAL scopes for an account. Returns custom scopes if configured,
   * otherwise returns null (caller should use global defaults).
   *
   * Per-account scopes allow different accounts to request different
   * permissions at login time. For example, a read-only account requests
   * only Mail.Read, Calendars.Read, etc.
   */
  getCustomScopes(alias) {
    const account = this.getAccount(alias);
    return account?.scopes || null;
  }
}

/**
 * Get the singleton AccountManager instance.
 * Lazy-initializes on first call so the file is only read when needed.
 */
export function getAccountManager() {
  if (!_instance) {
    _instance = new AccountManager();
  }
  return _instance;
}

/**
 * Resolve an account alias to its config.
 *
 * Resolution order:
 *   1. Explicit alias override (from --account flag)
 *   2. Default account (first added, or explicitly set via set-default)
 *   3. Error if no accounts configured
 *
 * Used by all CLI commands to determine which account's tokens to use.
 */
export async function resolveAccount(aliasOverride) {
  const manager = getAccountManager();
  const alias = aliasOverride || manager.getDefaultAlias();

  if (!alias) {
    console.error('No account configured. Run `outlook-cli account add <alias> --client-id <id>` first.');
    process.exit(1);
  }

  const account = manager.getAccount(alias);
  if (!account) {
    console.error(`Account "${alias}" not found. Run \`outlook-cli account list\` to see available accounts.`);
    process.exit(1);
  }

  return { account, alias };
}

/**
 * Reset singleton for testing — allows each test to start with a fresh manager.
 */
export function resetAccountManager() {
  _instance = null;
}
