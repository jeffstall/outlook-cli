/**
 * Delta Query engine for Microsoft Graph API.
 *
 * Delta queries are the efficient alternative to polling. Instead of re-fetching
 * all messages/events on every check, a delta query returns ONLY what changed
 * since the last call. Microsoft Graph tracks the sync state server-side and
 * encodes it in a "deltaLink" URL token.
 *
 * HOW IT WORKS:
 *   1. INITIAL SYNC: GET {resource}/delta → returns ALL items + deltaLink token
 *   2. INCREMENTAL SYNC: GET {deltaLink} → returns ONLY changes (added/modified/deleted)
 *   3. Deleted items come back as skeleton objects with an "@removed" property
 *
 * WHY THIS EXISTS:
 *   Mobile Outlook uses Azure push notifications (webhooks), but those require a
 *   publicly-accessible HTTPS endpoint — impractical for a CLI tool. Delta queries
 *   give us efficient "pull" updates: each call only returns net-new changes,
 *   making even frequent polling (every 30–60s) cheap in terms of data transfer
 *   and API quota.
 *
 * DELTA TOKEN LIFECYCLE:
 *   - Tokens are opaque URLs that include all original query parameters
 *   - They expire after ~30 days of inactivity (undocumented but observed)
 *   - If a delta token is invalid/expired, we detect the error and fall back
 *     to a full re-sync
 *   - Tokens are persisted to ~/.outlook-cli/delta-{alias}.json so the CLI
 *     can resume across restarts
 *
 * SUPPORTED RESOURCES:
 *   - Messages: /me/mailFolders/{folder}/messages/delta
 *   - Calendar: /me/calendarView/delta?startDateTime=...&endDateTime=...
 *
 * C# PORT NOTE: The .NET Microsoft.Graph SDK wraps delta queries as
 * .Delta().Request().GetAsync() with a DeltaLink property on the page object.
 * The raw REST approach used here maps more cleanly to HttpClient calls.
 */

import { readFileSync, writeFileSync, existsSync, mkdirSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');

/**
 * Persisted delta state for an account.
 *
 * Structure: { "mail:Inbox": "https://...deltaLink...", "calendar:2024": "..." }
 * Each key is a resource identifier, value is the full deltaLink URL.
 */
class DeltaStore {
  constructor(accountAlias) {
    this.filePath = join(CONFIG_DIR, `delta-${accountAlias}.json`);
    this._cache = null;
  }

  /**
   * Load delta tokens from disk. Returns an empty object on first run.
   * Caches in memory to avoid repeated disk reads during a watch session.
   */
  _load() {
    if (this._cache) return this._cache;

    if (!existsSync(CONFIG_DIR)) {
      mkdirSync(CONFIG_DIR, { recursive: true });
    }

    if (existsSync(this.filePath)) {
      try {
        this._cache = JSON.parse(readFileSync(this.filePath, 'utf-8'));
      } catch {
        // Corrupted file — start fresh
        this._cache = {};
      }
    } else {
      this._cache = {};
    }
    return this._cache;
  }

  /** Get the stored deltaLink for a resource key, or null if no prior sync. */
  getDeltaLink(resourceKey) {
    return this._load()[resourceKey] || null;
  }

  /** Persist a new deltaLink for a resource key. Writes to disk immediately. */
  setDeltaLink(resourceKey, deltaLink) {
    const data = this._load();
    data[resourceKey] = deltaLink;
    writeFileSync(this.filePath, JSON.stringify(data, null, 2));
  }

  /** Remove a stored deltaLink (used when token is expired/invalid). */
  clearDeltaLink(resourceKey) {
    const data = this._load();
    delete data[resourceKey];
    writeFileSync(this.filePath, JSON.stringify(data, null, 2));
  }
}

/**
 * Execute a delta query and return only the changes.
 *
 * FLOW:
 *   1. Check for stored deltaLink for this resource
 *   2. If found → use it (incremental sync — only changes)
 *   3. If not found → call the initial delta URL (full sync)
 *   4. Page through all results (follow @odata.nextLink)
 *   5. Store the final @odata.deltaLink for next time
 *   6. Return { added, modified, removed, isInitialSync }
 *
 * @param {object} client - Graph API client from graph/client.js
 * @param {string} resourceKey - Unique key for this watched resource (e.g., "mail:Inbox")
 * @param {string} initialDeltaUrl - The delta endpoint to use for first sync
 *   (e.g., "/me/mailFolders/Inbox/messages/delta?$select=...")
 * @param {DeltaStore} store - Delta token persistence
 * @returns {{ added: Array, modified: Array, removed: Array, isInitialSync: boolean }}
 */
export async function executeDeltaQuery(client, resourceKey, initialDeltaUrl, store) {
  const existingDeltaLink = store.getDeltaLink(resourceKey);
  const isInitialSync = !existingDeltaLink;

  // If we have a stored deltaLink, use it (incremental).
  // Otherwise, start from the beginning (initial full sync).
  let url = existingDeltaLink || initialDeltaUrl;
  const allItems = [];

  try {
    // Page through all results. Delta responses may span multiple pages,
    // each linked by @odata.nextLink. The final page has @odata.deltaLink.
    let pageCount = 0;
    const MAX_PAGES = 50; // Safety limit to prevent runaway pagination

    while (url && pageCount < MAX_PAGES) {
      const response = await client.get(url);
      pageCount++;

      if (response.value) {
        allItems.push(...response.value);
      }

      if (response['@odata.nextLink']) {
        // More pages of results — keep going
        url = response['@odata.nextLink'];
      } else if (response['@odata.deltaLink']) {
        // Final page — store the deltaLink for next time
        store.setDeltaLink(resourceKey, response['@odata.deltaLink']);
        url = null; // Done
      } else {
        // Unexpected: no nextLink or deltaLink. Stop to avoid infinite loop.
        url = null;
      }
    }
  } catch (err) {
    // Delta token might be expired or invalid.
    // Error codes: 410 Gone, 404 Not Found, or resyncRequired in error
    if (isDeltaTokenExpired(err)) {
      // Clear the stale token and retry with a full sync
      store.clearDeltaLink(resourceKey);
      return executeDeltaQuery(client, resourceKey, initialDeltaUrl, store);
    }
    throw err;
  }

  // Classify items into added/modified vs removed.
  // Items with "@removed" property have been deleted from the mailbox/calendar.
  // We can't reliably distinguish "added" from "modified" on incremental syncs
  // because Graph returns both as regular items. For initial sync, everything
  // is "added". For incremental, the caller treats all non-removed items as
  // "changed" events.
  const removed = [];
  const changed = [];

  for (const item of allItems) {
    if (item['@removed']) {
      removed.push({ id: item.id, reason: item['@removed'].reason });
    } else {
      changed.push(item);
    }
  }

  return {
    changed,           // New or modified items
    removed,           // Deleted items (skeleton with id + reason)
    isInitialSync,     // true on first sync (caller should skip notifications)
    itemCount: changed.length + removed.length,
  };
}

/**
 * Check if a Graph API error indicates an expired/invalid delta token.
 *
 * Known patterns:
 *   - HTTP 410 Gone (deltaLink expired)
 *   - HTTP 404 Not Found (resource changed)
 *   - Error code "resyncRequired" in the Graph error body
 */
function isDeltaTokenExpired(err) {
  if (err.statusCode === 410 || err.statusCode === 404) return true;
  // GraphApiError stores the Graph error code in graphCode
  const graphCode = err.graphCode || err.graphError?.code || '';
  if (graphCode === 'resyncRequired') return true;
  if (graphCode === 'InvalidDeltaToken') return true;
  return false;
}

/**
 * Build the delta endpoint URL for mail folder messages.
 *
 * @param {object} client - Graph client (for userPath)
 * @param {string} folder - Folder name (e.g., "Inbox")
 * @returns {string} Full delta URL path
 */
export function buildMailDeltaUrl(client, folder = 'Inbox') {
  const select = 'id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments';
  return `${client.userPath}/mailFolders/${encodeURIComponent(folder)}/messages/delta?$select=${select}`;
}

/**
 * Build the delta endpoint URL for calendar events.
 *
 * Calendar delta queries require startDateTime and endDateTime parameters
 * on the INITIAL request. These are then baked into the deltaLink token,
 * so subsequent calls automatically use the same window.
 *
 * We use a rolling window: from "now" to "30 days from now" by default.
 * This means the watcher tracks changes to events within the next month.
 *
 * @param {object} client - Graph client (for userPath)
 * @param {object} options - { startDateTime, endDateTime }
 * @returns {string} Full delta URL path
 */
export function buildCalendarDeltaUrl(client, options = {}) {
  const now = new Date();
  const start = options.startDateTime || now.toISOString();
  const end = options.endDateTime || new Date(now.getTime() + 30 * 24 * 60 * 60 * 1000).toISOString();

  return `${client.userPath}/calendarView/delta?startDateTime=${encodeURIComponent(start)}&endDateTime=${encodeURIComponent(end)}`;
}

/**
 * Create a DeltaStore for an account.
 * @param {string} accountAlias - Account alias
 * @returns {DeltaStore}
 */
export function createDeltaStore(accountAlias) {
  return new DeltaStore(accountAlias);
}
