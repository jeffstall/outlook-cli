/**
 * Tests for fast-poll mode with adaptive polling in the watcher.
 */

import { describe, it, expect, vi, afterEach } from 'vitest';
import { startWatcher } from '../../../src/node/watch/watcher.js';

// Mock the delta module
vi.mock('../../../src/node/watch/../graph/delta.js', () => {
  let callCount = 0;
  let mockResponses = [];

  return {
    executeDeltaQuery: vi.fn(async () => {
      const response = mockResponses[callCount] || {
        isInitialSync: callCount === 0,
        changed: [],
        removed: [],
      };
      callCount++;
      return response;
    }),
    buildMailDeltaUrl: vi.fn(() => 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages/delta'),
    buildCalendarDeltaUrl: vi.fn(() => 'https://graph.microsoft.com/v1.0/me/calendarView/delta'),
    createDeltaStore: vi.fn(() => ({
      getToken: vi.fn(() => null),
      setToken: vi.fn(),
    })),
    _setMockResponses: (responses) => { mockResponses = responses; callCount = 0; },
    _resetCallCount: () => { callCount = 0; },
    _getCallCount: () => callCount,
  };
});

describe('fast-poll mode', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('should accept interval below 30 seconds in fast-poll mode', async () => {
    const controller = new AbortController();
    const output = [];
    const originalWrite = process.stdout.write;
    process.stdout.write = (data) => { output.push(data); return true; };

    // Abort quickly after start
    setTimeout(() => controller.abort(), 200);

    await startWatcher({}, 'test-alias', {
      mode: 'fast-poll',
      interval: 5,
      mail: true,
      calendar: false,
      folder: 'Inbox',
      format: 'jsonl',
      signal: controller.signal,
    });

    process.stdout.write = originalWrite;

    // Should have emitted startup with adaptive interval info
    const events = output.map(line => JSON.parse(line));
    const startEvent = events.find(e => e.data?.message === 'Watch started');
    expect(startEvent).toBeTruthy();
    expect(startEvent.data.mode).toBe('fast-poll');
    expect(startEvent.data.interval).toContain('adaptive');
  });

  it('should use default poll mode when mode is not specified', async () => {
    const controller = new AbortController();
    const output = [];
    const originalWrite = process.stdout.write;
    process.stdout.write = (data) => { output.push(data); return true; };

    setTimeout(() => controller.abort(), 200);

    await startWatcher({}, 'test-alias', {
      interval: 60,
      mail: true,
      calendar: false,
      folder: 'Inbox',
      format: 'jsonl',
      signal: controller.signal,
    });

    process.stdout.write = originalWrite;

    const events = output.map(line => JSON.parse(line));
    const startEvent = events.find(e => e.data?.message === 'Watch started');
    expect(startEvent).toBeTruthy();
    expect(startEvent.data.mode).toBe('poll');
    expect(startEvent.data.interval).toBe('60s');
  });
});
