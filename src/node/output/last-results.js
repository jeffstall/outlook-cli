/**
 * Local short ID mapping for command results.
 *
 * When `mail inbox`, `mail search`, or `calendar today/week/range` displays results,
 * each item gets a short local ID (1, 2, etc.) that can be used in subsequent
 * commands instead of the full Graph API ID. Plain numbers are preferred over #N
 * syntax because # is the comment character in PowerShell.
 *
 * The mapping is stored in ~/.outlook-cli/last-results.json and is ephemeral —
 * it's overwritten every time a new list command runs. This is purely a UX
 * convenience so users don't have to copy/paste 200-character Graph IDs.
 *
 * The file also stores the account alias and result type (mail/calendar) so that
 * follow-up commands like `mail read 1` or `calendar view 1` can automatically
 * use the correct account without requiring `--account` again.
 */

import { existsSync, readFileSync, writeFileSync, mkdirSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const RESULTS_FILE = join(CONFIG_DIR, 'last-results.json');

/**
 * Save a mapping of short IDs (1, 2, ...) to full Graph API IDs, along with
 * the account that produced them and the result type.
 *
 * Called by list/search commands after displaying results. The stored accountAlias
 * lets follow-up commands (read, view, delete, send) automatically use the correct
 * account without the user re-specifying --account.
 *
 * @param {Array<{id: string}>} items - Array of Graph API objects with `id` property
 * @param {string} [accountAlias] - The account alias that produced these results (e.g., "work")
 * @param {string} [type] - The result type: "mail" or "calendar" (informational, for diagnostics)
 */
export function saveResultIds(items, accountAlias, type) {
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

  const data = {
    timestamp: new Date().toISOString(),
    count: items.length,
    ids: mapping,
  };

  // Only include accountAlias and type if provided — backward compatibility
  // with older code that doesn't pass them yet.
  if (accountAlias) data.accountAlias = accountAlias;
  if (type) data.type = type;

  writeFileSync(RESULTS_FILE, JSON.stringify(data, null, 2));
}

/**
 * Resolve a message/event ID — if it's a short ID like "1", "#1", or "3",
 * look it up in the last results. Otherwise return as-is (full Graph ID).
 *
 * Returns an object with the resolved ID and the account alias that produced
 * the original results. Commands should use the returned accountAlias when no
 * explicit --account flag was provided.
 *
 * Plain numeric IDs (without #) are the recommended format because # is the
 * comment character in PowerShell and causes silent failures.
 *
 * @param {string} idOrShort - Either a short ID (1, #1) or a full Graph API ID
 * @returns {{ id: string, accountAlias: string|null }} The resolved ID and source account
 */
export function resolveId(idOrShort) {
  if (!idOrShort) return { id: idOrShort, accountAlias: null };

  // Strip leading # if present (works in bash/cmd, but users should prefer plain numbers)
  const cleaned = idOrShort.startsWith('#') ? idOrShort.slice(1) : idOrShort;

  // Only resolve if it looks like a short numeric ID (1-999). Full Graph IDs are always
  // long alphanumeric strings, so this numeric check reliably distinguishes them.
  if (!/^\d{1,3}$/.test(cleaned)) {
    return { id: idOrShort, accountAlias: null };  // Full Graph ID — no account inference
  }

  if (!existsSync(RESULTS_FILE)) {
    console.error(`Error: No recent results found. Run a list command first to get short IDs.`);
    process.exit(1);
  }

  try {
    const data = JSON.parse(readFileSync(RESULTS_FILE, 'utf-8'));
    const fullId = data.ids?.[cleaned];
    if (!fullId) {
      console.error(`Error: ${cleaned} not found in last results (had ${data.count} items). Run a list command again.`);
      process.exit(1);
    }

    // Return the account that produced these results so the calling command can
    // automatically use the right account without requiring --account again.
    return { id: fullId, accountAlias: data.accountAlias || null };
  } catch {
    console.error('Error: Could not read last results file. Run a list command again.');
    process.exit(1);
  }
}
