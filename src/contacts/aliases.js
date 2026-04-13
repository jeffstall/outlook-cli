import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const ALIASES_FILE = join(CONFIG_DIR, 'aliases.json');

/**
 * Load aliases from disk.
 */
function loadAliases() {
  try {
    if (existsSync(ALIASES_FILE)) {
      return JSON.parse(readFileSync(ALIASES_FILE, 'utf-8'));
    }
  } catch {
    // Corrupted file — start fresh
  }
  return {};
}

/**
 * Save aliases to disk.
 */
function saveAliases(aliases) {
  mkdirSync(CONFIG_DIR, { recursive: true });
  writeFileSync(ALIASES_FILE, JSON.stringify(aliases, null, 2), 'utf-8');
}

/**
 * Set an alias (add or update).
 */
export function setAlias(name, email) {
  if (!name || !email) {
    throw new Error('Both alias name and email are required');
  }
  const key = name.toLowerCase().trim();
  if (key.includes('@')) {
    throw new Error('Alias name cannot contain "@" — use a short name like "fred"');
  }
  const aliases = loadAliases();
  aliases[key] = email.trim();
  saveAliases(aliases);
  return { name: key, email: email.trim() };
}

/**
 * Remove an alias.
 */
export function removeAlias(name) {
  const key = name.toLowerCase().trim();
  const aliases = loadAliases();
  if (!aliases[key]) {
    throw new Error(`Alias "${name}" not found`);
  }
  const email = aliases[key];
  delete aliases[key];
  saveAliases(aliases);
  return { name: key, email };
}

/**
 * List all aliases.
 */
export function listAliases() {
  const aliases = loadAliases();
  return Object.entries(aliases).map(([name, email]) => ({ name, email }));
}

/**
 * Get the email for an alias (case-insensitive).
 */
export function getAlias(name) {
  const aliases = loadAliases();
  return aliases[name.toLowerCase().trim()] || null;
}

/**
 * Resolve a name-or-email to an email address.
 * If input contains "@", returns it as-is.
 * Otherwise, looks up as an alias; throws if not found.
 */
export function resolveAlias(nameOrEmail) {
  if (!nameOrEmail) return nameOrEmail;
  const trimmed = nameOrEmail.trim();
  if (trimmed.includes('@')) return trimmed;

  const email = getAlias(trimmed);
  if (!email) {
    throw new Error(
      `"${trimmed}" is not an email address and no alias found. ` +
      `Add one with: outlook-cli contacts alias set ${trimmed} user@example.com`
    );
  }
  return email;
}

/**
 * Resolve a comma-separated list of names/emails to email addresses.
 */
export function resolveRecipients(recipientString) {
  if (!recipientString) return recipientString;
  return recipientString
    .split(',')
    .map(r => resolveAlias(r.trim()))
    .join(',');
}
