/**
 * Local short ID mapping for command results.
 *
 * When `mail inbox` or `mail search` displays results, each message gets a
 * short local ID (#1, #2, etc.) that can be used in subsequent commands
 * instead of the full Graph API message ID.
 *
 * The mapping is stored in ~/.outlook-cli/last-results.json and is ephemeral —
 * it's overwritten every time a new list command runs. This is purely a UX
 * convenience so users don't have to copy/paste 200-character Graph IDs.
 */

import { existsSync, readFileSync, writeFileSync, mkdirSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const RESULTS_FILE = join(CONFIG_DIR, 'last-results.json');

/**
 * Save a mapping of short IDs (#1, #2, ...) to full Graph API IDs.
 * Called by list/search commands after displaying results.
 *
 * @param {Array<{id: string}>} items - Array of Graph API objects with `id` property
 */
export function saveResultIds(items) {
  if (!items || items.length === 0) return;
  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true });
  }

  const mapping = {};
  for (let i = 0; i < items.length; i++) {
    const id = items[i]?.id || items[i]?.Id;
    if (id) {
      mapping[String(i + 1)] = id;
    }
  }

  writeFileSync(RESULTS_FILE, JSON.stringify({
    timestamp: new Date().toISOString(),
    count: items.length,
    ids: mapping,
  }, null, 2));
}

/**
 * Resolve a message ID — if it's a short ID like "1", "#1", or "3",
 * look it up in the last results. Otherwise return as-is (full Graph ID).
 *
 * @param {string} idOrShort - Either a short ID (#1, 1) or a full Graph API ID
 * @returns {string} The full Graph API ID
 */
export function resolveId(idOrShort) {
  if (!idOrShort) return idOrShort;

  // Strip leading # if present
  const cleaned = idOrShort.startsWith('#') ? idOrShort.slice(1) : idOrShort;

  // Only resolve if it looks like a short numeric ID (1-999)
  if (!/^\d{1,3}$/.test(cleaned)) {
    return idOrShort;  // It's a full Graph ID, return as-is
  }

  if (!existsSync(RESULTS_FILE)) {
    console.error(`Error: No recent results found. Run 'mail inbox' or 'mail search' first to get short IDs.`);
    process.exit(1);
  }

  try {
    const data = JSON.parse(readFileSync(RESULTS_FILE, 'utf-8'));
    const fullId = data.ids?.[cleaned];
    if (!fullId) {
      console.error(`Error: #${cleaned} not found in last results (had ${data.count} items). Run 'mail inbox' again.`);
      process.exit(1);
    }
    return fullId;
  } catch {
    console.error('Error: Could not read last results file. Run "mail inbox" again.');
    process.exit(1);
  }
}
