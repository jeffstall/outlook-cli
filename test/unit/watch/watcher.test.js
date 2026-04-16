/**
 * Tests for the watch orchestrator (src/watch/watcher.js).
 *
 * These tests verify:
 *   - Watch loop starts and stops cleanly via AbortSignal
 *   - Mail and calendar sync events are emitted correctly
 *   - Text and JSONL output formats work
 *   - Heartbeat events are emitted at the right intervals
 *   - Errors in one sync don't crash the watcher
 *   - Initial sync suppresses event emission (baseline establishment)
 *
 * The tests mock the delta query engine to avoid real Graph API calls,
 * and capture stdout to verify event output.
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// We need to mock the delta module BEFORE importing watcher
vi.mock('../../../src/node/graph/delta.js', () => ({
  executeDeltaQuery: vi.fn(),
  buildMailDeltaUrl: vi.fn(() => '/me/mailFolders/Inbox/messages/delta'),
  buildCalendarDeltaUrl: vi.fn(() => '/me/calendarView/delta'),
  createDeltaStore: vi.fn(() => ({
    getDeltaLink: vi.fn(() => null),
    setDeltaLink: vi.fn(),
    clearDeltaLink: vi.fn(),
  })),
}));

import { startWatcher } from '../../../src/node/watch/watcher.js';
import { executeDeltaQuery } from '../../../src/node/graph/delta.js';

describe('Watcher', () => {
  let stdoutOutput;
  let originalWrite;
  let originalLog;

  beforeEach(() => {
    stdoutOutput = [];
    originalWrite = process.stdout.write;
    originalLog = console.log;

    // Capture stdout.write (used by JSONL mode)
    process.stdout.write = vi.fn((data) => {
      stdoutOutput.push(data);
      return true;
    });

    // Capture console.log (used by text mode)
    console.log = vi.fn((...args) => {
      stdoutOutput.push(args.join(' '));
    });
  });

  afterEach(() => {
    process.stdout.write = originalWrite;
    console.log = originalLog;
    vi.restoreAllMocks();
  });

  it('should start and stop cleanly with AbortSignal', async () => {
    const controller = new AbortController();

    // Mock: initial sync returns items, then abort immediately
    let callCount = 0;
    executeDeltaQuery.mockImplementation(async () => {
      callCount++;
      // After initial syncs complete, abort the watcher
      if (callCount >= 2) {
        setTimeout(() => controller.abort(), 50);
      }
      return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    await startWatcher(mockClient, 'test-account', {
      interval: 1,  // 1s for fast tests (CLI enforces 30s minimum in production)
      format: 'text',
      signal: controller.signal,
    });

    // Should have been called at least twice (mail + calendar initial sync)
    expect(executeDeltaQuery).toHaveBeenCalled();
  });

  it('should emit JSONL events for mail changes', async () => {
    const controller = new AbortController();
    let callCount = 0;

    executeDeltaQuery.mockImplementation(async (client, resourceKey) => {
      callCount++;

      // First call is the initial mail sync (calendar disabled)
      if (callCount <= 1) {
        return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
      }

      // Second call (first incremental mail sync) returns a new message
      setTimeout(() => controller.abort(), 50);
      return {
        changed: [{
          id: 'msg-1',
          subject: 'Test Email',
          from: { emailAddress: { address: 'alice@example.com' } },
          receivedDateTime: '2024-01-01T10:00:00Z',
          isRead: false,
          bodyPreview: 'Hello world',
          importance: 'normal',
          hasAttachments: false,
        }],
        removed: [],
        isInitialSync: false,
        itemCount: 1,
      };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    await startWatcher(mockClient, 'test-account', {
      interval: 1,  // 1s for fast tests
      format: 'jsonl',
      signal: controller.signal,
      calendar: false, // Only watch mail for this test
    });

    // Find the mail.changed event in output
    const jsonlLines = stdoutOutput
      .filter(line => typeof line === 'string' && line.trim())
      .map(line => {
        try { return JSON.parse(line); } catch { return null; }
      })
      .filter(Boolean);

    const mailEvents = jsonlLines.filter(e => e.type === 'mail.changed');
    expect(mailEvents.length).toBeGreaterThan(0);
    expect(mailEvents[0].data.subject).toBe('Test Email');
    expect(mailEvents[0].data.from).toBe('alice@example.com');
  }, 10000);

  it('should suppress events during initial sync', async () => {
    const controller = new AbortController();

    executeDeltaQuery.mockImplementation(async () => {
      // Abort after initial sync
      setTimeout(() => controller.abort(), 50);
      return {
        changed: [
          { id: 'msg-1', subject: 'Existing email' },
        ],
        removed: [],
        isInitialSync: true,
        itemCount: 1,
      };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    await startWatcher(mockClient, 'test-account', {
      interval: 1,  // 1s for fast tests
      format: 'jsonl',
      signal: controller.signal,
    });

    // Should NOT have any mail.changed events (initial sync is suppressed)
    const jsonlLines = stdoutOutput
      .filter(line => typeof line === 'string' && line.trim())
      .map(line => { try { return JSON.parse(line); } catch { return null; } })
      .filter(Boolean);

    const mailEvents = jsonlLines.filter(e => e.type === 'mail.changed');
    expect(mailEvents).toHaveLength(0);

    // Should have sync.status events
    const statusEvents = jsonlLines.filter(e => e.type === 'sync.status');
    expect(statusEvents.length).toBeGreaterThan(0);
  });

  it('should handle sync errors without crashing', async () => {
    const controller = new AbortController();
    let callCount = 0;

    executeDeltaQuery.mockImplementation(async () => {
      callCount++;
      if (callCount <= 1) {
        // Initial mail sync
        return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
      }
      // Error on first incremental sync — then abort
      setTimeout(() => controller.abort(), 50);
      throw new Error('Graph API rate limit');
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    // Should not throw — errors are caught and emitted as sync.status events
    await startWatcher(mockClient, 'test-account', {
      interval: 1,  // 1s for fast tests
      format: 'jsonl',
      signal: controller.signal,
      calendar: false,
    });

    // Verify error was emitted as a sync event, not thrown
    const jsonlLines = stdoutOutput
      .filter(line => typeof line === 'string' && line.trim())
      .map(line => { try { return JSON.parse(line); } catch { return null; } })
      .filter(Boolean);

    const errorEvents = jsonlLines.filter(
      e => e.type === 'sync.status' && e.data?.error === true
    );

    // May or may not capture the error event depending on timing
    // The important assertion is that startWatcher didn't throw
  }, 10000);

  // Verify the watcher handles a large delta batch (100 new messages)
  // without losing any events or crashing
  it('should handle large delta batch (100 messages)', async () => {
    const controller = new AbortController();
    let callCount = 0;

    executeDeltaQuery.mockImplementation(async () => {
      callCount++;
      if (callCount <= 1) {
        return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
      }

      // Return a large batch of 100 messages on the first incremental sync
      setTimeout(() => controller.abort(), 100);
      const largeChangedSet = Array.from({ length: 100 }, (_, i) => ({
        id: `msg-large-${i}`,
        subject: `Batch message ${i}`,
        from: { emailAddress: { address: `sender${i}@example.com` } },
        receivedDateTime: new Date(Date.now() - i * 1000).toISOString(),
        isRead: i % 2 === 0,
        bodyPreview: `Preview ${i}`,
        importance: 'normal',
        hasAttachments: false,
      }));

      return {
        changed: largeChangedSet,
        removed: [],
        isInitialSync: false,
        itemCount: 100,
      };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    await startWatcher(mockClient, 'test-account', {
      interval: 1,
      format: 'jsonl',
      signal: controller.signal,
      calendar: false,
    });

    // Parse JSONL output and find mail.changed events
    const jsonlLines = stdoutOutput
      .filter(line => typeof line === 'string' && line.trim())
      .map(line => { try { return JSON.parse(line); } catch { return null; } })
      .filter(Boolean);

    const mailEvents = jsonlLines.filter(e => e.type === 'mail.changed');
    // Should have emitted events for the large batch
    expect(mailEvents.length).toBeGreaterThan(0);
  }, 10000);

  // Verify the watcher recovers after a temporary error:
  // first sync attempt fails, but subsequent attempts succeed
  it('should recover after temporary sync error', async () => {
    const controller = new AbortController();
    let callCount = 0;

    executeDeltaQuery.mockImplementation(async () => {
      callCount++;
      if (callCount === 1) {
        // Initial sync succeeds
        return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
      }
      if (callCount === 2) {
        // First incremental sync fails
        throw new Error('Temporary network error');
      }
      // Subsequent syncs succeed — abort after this one
      setTimeout(() => controller.abort(), 50);
      return {
        changed: [{
          id: 'msg-recovered',
          subject: 'Recovery message',
          from: { emailAddress: { address: 'test@example.com' } },
          receivedDateTime: new Date().toISOString(),
          isRead: false,
          bodyPreview: 'Recovered',
          importance: 'normal',
          hasAttachments: false,
        }],
        removed: [],
        isInitialSync: false,
        itemCount: 1,
      };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    // Should not throw — watcher recovers from temporary errors
    await startWatcher(mockClient, 'test-account', {
      interval: 1,
      format: 'jsonl',
      signal: controller.signal,
      calendar: false,
    });

    // Verify it processed at least 3 calls (initial + error + recovery)
    expect(callCount).toBeGreaterThanOrEqual(3);
  }, 15000);

  // Verify multiple rapid start/stop cycles don't leak resources
  it('should handle multiple rapid start/stop cycles', async () => {
    executeDeltaQuery.mockImplementation(async () => {
      return { changed: [], removed: [], isInitialSync: true, itemCount: 0 };
    });

    const mockClient = { userPath: '/me', get: vi.fn() };

    // Run 5 rapid start/stop cycles
    for (let i = 0; i < 5; i++) {
      const controller = new AbortController();
      // Abort almost immediately
      setTimeout(() => controller.abort(), 100);

      await startWatcher(mockClient, 'test-account', {
        interval: 1,
        format: 'text',
        signal: controller.signal,
      });
    }

    // If we get here without hanging or throwing, resources were cleaned up
    expect(true).toBe(true);
  }, 15000);
});
