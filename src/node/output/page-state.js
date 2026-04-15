/**
 * Page cursor state for paginated list commands.
 *
 * Stores the @odata.nextLink from the last paginated response so that
 * `--page next` can continue from where the user left off. The state
 * is stored per-command (e.g., "mail-inbox", "mail-search") so that
 * different commands don't interfere with each other.
 *
 * File: ~/.outlook-cli/page-state.json
 * Format: { "mail-inbox": { nextLink, prevSkip, top, timestamp }, ... }
 */

import { existsSync, readFileSync, writeFileSync, mkdirSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const PAGE_FILE = join(CONFIG_DIR, 'page-state.json');

/**
 * Save pagination cursor after a paginated response.
 *
 * @param {string} command - Command key (e.g., "mail-inbox", "mail-search")
 * @param {object} state - Pagination state
 * @param {string|null} state.nextLink - @odata.nextLink URL for next page
 * @param {number} state.currentSkip - Current skip offset
 * @param {number} state.top - Page size used
 * @param {number} state.resultCount - Number of items returned
 */
export function savePageState(command, state) {
  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true });
  }

  let allState = {};
  if (existsSync(PAGE_FILE)) {
    try {
      allState = JSON.parse(readFileSync(PAGE_FILE, 'utf-8'));
    } catch {
      allState = {};
    }
  }

  allState[command] = {
    nextLink: state.nextLink || null,
    currentSkip: state.currentSkip || 0,
    top: state.top || 25,
    resultCount: state.resultCount || 0,
    timestamp: new Date().toISOString(),
  };

  writeFileSync(PAGE_FILE, JSON.stringify(allState, null, 2));
}

/**
 * Get the saved page state for a command.
 *
 * @param {string} command - Command key
 * @returns {object|null} Saved state or null if none
 */
export function getPageState(command) {
  if (!existsSync(PAGE_FILE)) return null;

  try {
    const allState = JSON.parse(readFileSync(PAGE_FILE, 'utf-8'));
    return allState[command] || null;
  } catch {
    return null;
  }
}

/**
 * Clear page state for a command (or all commands).
 *
 * @param {string} [command] - Command key; if omitted, clears all
 */
export function clearPageState(command) {
  if (!existsSync(PAGE_FILE)) return;

  if (!command) {
    writeFileSync(PAGE_FILE, '{}');
    return;
  }

  try {
    const allState = JSON.parse(readFileSync(PAGE_FILE, 'utf-8'));
    delete allState[command];
    writeFileSync(PAGE_FILE, JSON.stringify(allState, null, 2));
  } catch {
    // Ignore
  }
}
