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
    it('should build URL for default Inbox', () => {
      const client = { userPath: '/me' };
      const url = buildMailDeltaUrl(client);
      expect(url).toContain('/me/mailFolders/Inbox/messages/delta');
      expect(url).toContain('$select=');
    });

    it('should build URL for custom folder', () => {
      const client = { userPath: '/me' };
      const url = buildMailDeltaUrl(client, 'Sent Items');
      expect(url).toContain('/me/mailFolders/Sent%20Items/messages/delta');
    });

    it('should use delegate userPath', () => {
      const client = { userPath: '/users/fred%40example.com' };
      const url = buildMailDeltaUrl(client, 'Inbox');
      expect(url).toContain('/users/fred%40example.com/mailFolders/Inbox/messages/delta');
    });
  });

  describe('buildCalendarDeltaUrl', () => {
    it('should build URL with default 30-day window', () => {
      const client = { userPath: '/me' };
      const url = buildCalendarDeltaUrl(client);
      expect(url).toContain('/me/calendarView/delta');
      expect(url).toContain('startDateTime=');
      expect(url).toContain('endDateTime=');
    });

    it('should build URL with custom date range', () => {
      const client = { userPath: '/me' };
      const url = buildCalendarDeltaUrl(client, {
        startDateTime: '2024-01-01T00:00:00Z',
        endDateTime: '2024-02-01T00:00:00Z',
      });
      expect(url).toContain('startDateTime=2024-01-01');
      expect(url).toContain('endDateTime=2024-02-01');
    });

    it('should use delegate userPath', () => {
      const client = { userPath: '/users/wilma%40example.com' };
      const url = buildCalendarDeltaUrl(client);
      expect(url).toContain('/users/wilma%40example.com/calendarView/delta');
    });
  });
});
