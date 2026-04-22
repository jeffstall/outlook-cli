/**
 * Contact alias storage — local shortcut names for email addresses.
 *
 * FILE-BASED STORAGE: Aliases are stored as a flat JSON object in
 * ~/.outlook-cli/aliases.json. The format is { "alias": "email@example.com" }.
 * This is intentionally simple — no database, no encryption, no sync.
 * The file is human-editable and can be version-controlled.
 *
 * CASE-INSENSITIVITY: All alias names are lowercased on write AND on lookup.
 * This means "Fred", "fred", and "FRED" all map to the same alias. The "@"
 * character is forbidden in alias names so we can distinguish aliases from
 * raw email addresses — if input contains "@", it's treated as a literal email.
 *
 * KEY DISTINCTION — resolveAlias vs resolveRecipients:
 *   - resolveAlias(value) — resolves a SINGLE token (alias name or email).
 *     Used by --as, individual attendee values, etc.
 *   - resolveRecipients(csv) — resolves a COMMA-SEPARATED string, calling
 *     resolveAlias on each token. Used by --to, --cc, --bcc fields.
 *
 * C# PORT NOTE: Reimplement as a simple JSON file reader/writer. Consider using
 * a ConcurrentDictionary if multi-threaded access is needed.
 */

import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const ALIASES_FILE = join(CONFIG_DIR, 'aliases.json');

/**
 * Load aliases from disk. Returns empty object on missing or corrupted file
 * so the CLI gracefully degrades (no aliases configured yet).
 */
function loadAliases() {
  try {
    if (existsSync(ALIASES_FILE)) {
      return JSON.parse(readFileSync(ALIASES_FILE, 'utf-8'));
    }
  } catch {
    // Corrupted file — start fresh rather than crashing
  }
  return {};
}

/**
 * Save aliases to disk. Creates config dir if it doesn't exist.
 */
function saveAliases(aliases) {
  mkdirSync(CONFIG_DIR, { recursive: true });
  writeFileSync(ALIASES_FILE, JSON.stringify(aliases, null, 2), 'utf-8');
}

/**
 * Set an alias (add or update). Name is lowercased for case-insensitive lookup.
 * The "@" check prevents confusion between alias names and email addresses.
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
 * Resolve a SINGLE name-or-email token to an email address.
 *
 * Decision logic:
 *   1. If input contains "@" → treat as a literal email address, return as-is
 *   2. Otherwise → look up as an alias; throw if not found
 *
 * This is the core resolution function used by --as, individual attendees, etc.
 */
export function resolveAlias(nameOrEmail) {
  if (!nameOrEmail) return nameOrEmail;
  const trimmed = nameOrEmail.trim();

  // "@" presence is the heuristic that distinguishes emails from alias names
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
 * Resolve a COMMA-SEPARATED list of names/emails to email addresses.
 *
 * Splits on comma, resolves each token via resolveAlias, then re-joins.
 * Used for --to, --cc, --bcc fields that accept multiple recipients.
 */
export function resolveRecipients(recipientString) {
  if (!recipientString) return recipientString;
  return recipientString
    .split(',')
    .map(r => resolveAlias(r.trim()))
    .join(',');
}
