import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const ACCOUNTS_FILE = join(CONFIG_DIR, 'accounts.json');

let _instance = null;

function ensureConfigDir() {
  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true });
  }
}

function loadAccounts() {
  ensureConfigDir();
  if (!existsSync(ACCOUNTS_FILE)) {
    return { defaultAccount: null, accounts: {} };
  }
  try {
    return JSON.parse(readFileSync(ACCOUNTS_FILE, 'utf-8'));
  } catch {
    return { defaultAccount: null, accounts: {} };
  }
}

function saveAccounts(data) {
  ensureConfigDir();
  writeFileSync(ACCOUNTS_FILE, JSON.stringify(data, null, 2), 'utf-8');
}

class AccountManager {
  constructor() {
    this.data = loadAccounts();
  }

  reload() {
    this.data = loadAccounts();
  }

  save() {
    saveAccounts(this.data);
  }

  getAccount(alias) {
    return this.data.accounts[alias] || null;
  }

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

  removeAccount(alias) {
    delete this.data.accounts[alias];
    if (this.data.defaultAccount === alias) {
      const remaining = Object.keys(this.data.accounts);
      this.data.defaultAccount = remaining.length > 0 ? remaining[0] : null;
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
}

/**
 * Get the singleton AccountManager instance.
 */
export function getAccountManager() {
  if (!_instance) {
    _instance = new AccountManager();
  }
  return _instance;
}

/**
 * Resolve an account alias to its config, creating a graph-ready object.
 * Used by CLI commands to quickly get account details.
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
 * Reset singleton for testing.
 */
export function resetAccountManager() {
  _instance = null;
}
