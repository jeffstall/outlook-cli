/**
 * Tests for the delta query engine (src/graph/delta.js).
 *
 * These tests verify the delta sync logic without hitting the real Graph API.
 * We mock the GraphClient to simulate various delta query response patterns:
 *   - Initial full sync (no prior deltaLink)
 *   - Incremental sync (existing deltaLink → only changes returned)
 *   - Pagination (multiple pages of delta results)
 *   - Deleted items (@removed markers)
 *   - Expired delta tokens (fallback to full re-sync)
 *   - URL construction for mail and calendar delta endpoints
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  executeDeltaQuery,
  buildMailDeltaUrl,
  buildCalendarDeltaUrl,
  createDeltaStore,
} from '../../../src/node/graph/delta.js';
import { existsSync, unlinkSync, mkdirSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';

// ── Helper: Create a mock Graph client ──────────────────────────────────

function createMockClient(responses) {
  // responses is an array of response objects returned in sequence
  let callIndex = 0;
  return {
    userPath: '/me',
    get: vi.fn(async (url) => {
      if (callIndex < responses.length) {
        return responses[callIndex++];
      }
      throw new Error('No more mock responses');
    }),
  };
}

// ── Helper: Create a temporary DeltaStore ───────────────────────────────

function createTempStore() {
  const tmpDir = join(tmpdir(), `outlook-cli-test-${Date.now()}-${Math.random().toString(36).slice(2)}`);
  mkdirSync(tmpDir, { recursive: true });

  // We need a DeltaStore that writes to a temp directory.
  // Since DeltaStore uses CONFIG_DIR internally, we create a mock store.
  const store = {
    _data: {},
    getDeltaLink(key) { return this._data[key] || null; },
    setDeltaLink(key, value) { this._data[key] = value; },
    clearDeltaLink(key) { delete this._data[key]; },
  };

  return store;
}

// ── Tests ───────────────────────────────────────────────────────────────

describe('Delta Query Engine', () => {
  let store;

  beforeEach(() => {
    store = createTempStore();
  });

  describe('executeDeltaQuery', () => {
    // WHY: The very first sync has no stored deltaLink, so the engine must
    // hit the base delta endpoint and return ALL items. If this fails, watch
    // mode cannot bootstrap — it would never discover existing messages.
    // A failure also means the deltaLink from the response isn't being
    // persisted, breaking all subsequent incremental syncs.
    it('should perform initial sync when no deltaLink exists', async () => {
      const client = createMockClient([
        {
          value: [
            { id: 'msg-1', subject: 'Hello' },
            { id: 'msg-2', subject: 'World' },
          ],
          '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=abc123',
        },
      ]);

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      expect(result.isInitialSync).toBe(true);
      expect(result.changed).toHaveLength(2);
      expect(result.removed).toHaveLength(0);
      expect(result.changed[0].subject).toBe('Hello');
      expect(result.changed[1].subject).toBe('World');

      // DeltaLink should be stored for next time
      expect(store.getDeltaLink('mail:Inbox')).toBe(
        'https://graph.microsoft.com/delta?token=abc123'
      );
    });

    // WHY: Incremental sync is the steady-state path — it must use the
    // stored deltaLink (not the base URL) so Graph returns only changes
    // since the last sync. If this fails, every poll re-downloads the
    // entire mailbox, wasting bandwidth and generating duplicate
    // notifications in watch mode.
    it('should perform incremental sync when deltaLink exists', async () => {
      // Pre-seed a deltaLink (simulating a prior sync)
      store.setDeltaLink('mail:Inbox', 'https://graph.microsoft.com/delta?token=prev');

      const client = createMockClient([
        {
          value: [
            { id: 'msg-3', subject: 'New message' },
          ],
          '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=updated',
        },
      ]);

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      // Should NOT be initial sync since we had a prior deltaLink
      expect(result.isInitialSync).toBe(false);
      expect(result.changed).toHaveLength(1);
      expect(result.changed[0].subject).toBe('New message');

      // Should have used the stored deltaLink URL
      expect(client.get).toHaveBeenCalledWith(
        'https://graph.microsoft.com/delta?token=prev'
      );

      // DeltaLink should be updated
      expect(store.getDeltaLink('mail:Inbox')).toBe(
        'https://graph.microsoft.com/delta?token=updated'
      );
    });

    // WHY: Graph returns large result sets across multiple pages linked by
    // @odata.nextLink. The engine must follow every nextLink until it
    // receives a @odata.deltaLink (the terminal page). If pagination
    // stops early, items are silently lost — watch mode would miss
    // messages and never know.
    it('should handle pagination (multiple pages)', async () => {
      const client = createMockClient([
        {
          value: [{ id: 'msg-1', subject: 'Page 1' }],
          '@odata.nextLink': 'https://graph.microsoft.com/delta?skiptoken=page2',
        },
        {
          value: [{ id: 'msg-2', subject: 'Page 2' }],
          '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=final',
        },
      ]);

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      expect(result.changed).toHaveLength(2);
      expect(result.changed[0].subject).toBe('Page 1');
      expect(result.changed[1].subject).toBe('Page 2');
      expect(client.get).toHaveBeenCalledTimes(2);
    });

    // WHY: Graph marks deleted items with an @removed annotation instead
    // of omitting them. The engine must separate these into the `removed`
    // array so watch-mode rules can react to deletions (e.g., logging,
    // counter updates). If @removed items leak into `changed`, downstream
    // code tries to render a message with no subject/body and crashes.
    it('should classify removed items correctly', async () => {
      store.setDeltaLink('mail:Inbox', 'https://graph.microsoft.com/delta?token=prev');

      const client = createMockClient([
        {
          value: [
            { id: 'msg-new', subject: 'New one' },
            { id: 'msg-deleted', '@removed': { reason: 'deleted' } },
          ],
          '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=next',
        },
      ]);

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      expect(result.changed).toHaveLength(1);
      expect(result.changed[0].subject).toBe('New one');
      expect(result.removed).toHaveLength(1);
      expect(result.removed[0].id).toBe('msg-deleted');
      expect(result.removed[0].reason).toBe('deleted');
    });

    // WHY: Delta tokens expire server-side (Graph returns 410 Gone). The
    // engine must catch this, clear the stale token, and fall back to a
    // full initial sync. If this recovery path is broken, watch mode
    // enters an infinite retry loop against the expired token — a hard
    // outage that only a manual cache wipe would fix.
    it('should handle expired delta token by re-syncing', async () => {
      store.setDeltaLink('mail:Inbox', 'https://graph.microsoft.com/delta?token=expired');

      let callCount = 0;
      const client = {
        userPath: '/me',
        get: vi.fn(async (url) => {
          callCount++;
          if (callCount === 1) {
            // First call uses expired token → 410 Gone
            const err = new Error('Gone');
            err.statusCode = 410;
            throw err;
          }
          // After clearing token, should use the initial URL
          return {
            value: [{ id: 'msg-1', subject: 'Fresh sync' }],
            '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=fresh',
          };
        }),
      };

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      // Should have fallen back to full re-sync
      expect(result.isInitialSync).toBe(true);
      expect(result.changed).toHaveLength(1);
      expect(result.changed[0].subject).toBe('Fresh sync');

      // Old token should be cleared, new one stored
      expect(store.getDeltaLink('mail:Inbox')).toBe(
        'https://graph.microsoft.com/delta?token=fresh'
      );
    });

    // WHY: "No changes since last sync" is the most common response in
    // steady-state watch mode. The engine must return empty arrays (not
    // null/undefined) and a zero itemCount so callers can safely iterate
    // without null-checks. A failure here would cause watch mode to crash
    // on every quiet polling interval.
    it('should handle empty delta response (no changes)', async () => {
      store.setDeltaLink('mail:Inbox', 'https://graph.microsoft.com/delta?token=prev');

      const client = createMockClient([
        {
          value: [],
          '@odata.deltaLink': 'https://graph.microsoft.com/delta?token=same',
        },
      ]);

      const result = await executeDeltaQuery(
        client, 'mail:Inbox', '/me/mailFolders/Inbox/messages/delta', store
      );

      expect(result.isInitialSync).toBe(false);
      expect(result.changed).toHaveLength(0);
      expect(result.removed).toHaveLength(0);
      expect(result.itemCount).toBe(0);
    });
  });

  describe('buildMailDeltaUrl', () => {
    // WHY: The default Inbox URL must include $select to limit which
    // fields Graph returns — without it, delta responses include full
    // message bodies, ballooning bandwidth on every poll. If the URL
    // structure is wrong, Graph returns 400 and watch mode cannot start.
    it('should build URL for default Inbox', () => {
      const client = { userPath: '/me' };
      const url = buildMailDeltaUrl(client);
      expect(url).toContain('/me/mailFolders/Inbox/messages/delta');
      expect(url).toContain('$select=');
    });

    // WHY: Folder names with spaces (e.g., "Sent Items") must be
    // URL-encoded in the Graph path segment. If encoding is skipped,
    // Graph returns 404 for any non-single-word folder name — silently
    // breaking watch rules that target custom folders.
    it('should build URL for custom folder', () => {
      const client = { userPath: '/me' };
      const url = buildMailDeltaUrl(client, 'Sent Items');
      expect(url).toContain('/me/mailFolders/Sent%20Items/messages/delta');
    });

    // WHY: Delegate access (--as flag) routes requests through
    // /users/{email} instead of /me. The delta URL must honour the
    // client's userPath so shared-mailbox watch mode queries the
    // correct mailbox. A hardcoded /me would silently poll the
    // wrong account.
    it('should use delegate userPath', () => {
      const client = { userPath: '/users/fred%40example.com' };
      const url = buildMailDeltaUrl(client, 'Inbox');
      expect(url).toContain('/users/fred%40example.com/mailFolders/Inbox/messages/delta');
    });
  });

  describe('buildCalendarDeltaUrl', () => {
    // WHY: Calendar delta requires startDateTime/endDateTime params to
    // scope the calendarView window. The default 30-day range must be
    // applied automatically so callers don't have to compute dates
    // themselves. Missing date params cause Graph to return 400.
    it('should build URL with default 30-day window', () => {
      const client = { userPath: '/me' };
      const url = buildCalendarDeltaUrl(client);
      expect(url).toContain('/me/calendarView/delta');
      expect(url).toContain('startDateTime=');
      expect(url).toContain('endDateTime=');
    });

    // WHY: Users may specify an explicit date range for calendar watch
    // (e.g., "next quarter's events only"). The builder must pass these
    // through verbatim. If defaults override explicit dates, the user
    // gets events outside their requested window — noisy and confusing.
    it('should build URL with custom date range', () => {
      const client = { userPath: '/me' };
      const url = buildCalendarDeltaUrl(client, {
        startDateTime: '2024-01-01T00:00:00Z',
        endDateTime: '2024-02-01T00:00:00Z',
      });
      expect(url).toContain('startDateTime=2024-01-01');
      expect(url).toContain('endDateTime=2024-02-01');
    });

    // WHY: Same delegate-access concern as mail: calendar delta must
    // route through /users/{email} when watching a shared calendar.
    // A hardcoded /me would poll the operator's calendar instead of
    // the delegated user's — a silent, hard-to-diagnose data leak.
    it('should use delegate userPath', () => {
      const client = { userPath: '/users/wilma%40example.com' };
      const url = buildCalendarDeltaUrl(client);
      expect(url).toContain('/users/wilma%40example.com/calendarView/delta');
    });
  });
});
