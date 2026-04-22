/**
 * Fast-poll mode — adaptive polling for near-real-time watch
 *
 * PURPOSE:
 *   Verifies that the watcher supports a "fast-poll" mode that bypasses the
 *   normal 30-second minimum interval, enabling near-real-time monitoring.
 *   Also confirms the default poll mode still works with fixed intervals.
 *
 * WHAT'S TESTED:
 *   - fast-poll mode: accepts sub-30s intervals, reports mode as 'fast-poll'
 *     and interval as 'adaptive' in the startup event
 *   - default poll mode: omitting the mode option falls back to 'poll' with
 *     a fixed interval string (e.g. '60s')
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/watch/fast-poll.test.js
 *   - If the startup event is missing, check that startWatcher emits a
 *     'Watch started' JSONL event before the first delta poll.
 *   - If mode/interval values change, inspect watcher.js startup logic.
 *
 * RELATED FILES:
 *   - src/node/watch/watcher.js        — startWatcher(), the module under test
 *   - src/node/graph/delta.js           — delta query engine, fully mocked here
 */

import { describe, it, expect, vi, afterEach } from 'vitest';
import { startWatcher } from '../../../src/node/watch/watcher.js';

// ── Delta module mock ────────────────────────────────────────────────
// The entire delta module is replaced so the watcher never hits the
// network. Call-count tracking lets tests verify polling cadence if
// needed; _setMockResponses allows per-test response scripting.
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

// ── Fast-poll mode ───────────────────────────────────────────────────
describe('fast-poll mode', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  // WHY: Fast-poll mode exists so power users and automation pipelines can
  // poll more aggressively than the default 30s floor. The watcher must
  // accept the short interval, label the mode 'fast-poll', and advertise
  // 'adaptive' so downstream consumers know the cadence may vary.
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

  // WHY: When no mode is specified the watcher must fall back to standard
  // 'poll' mode with a fixed, human-readable interval string. This guards
  // against accidentally defaulting to fast-poll (which would hammer the API).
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
