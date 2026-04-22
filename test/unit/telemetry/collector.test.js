/**
 * Tests for src/node/telemetry/collector.js — TelemetryCollector
 *
 * The TelemetryCollector provides opt-in local telemetry for diagnostics:
 * - Ring buffer for in-memory event storage (configurable size, FIFO eviction)
 * - Process snapshots (heap, RSS, CPU, uptime)
 * - SQLite persistence via flush() for post-mortem analysis
 * - Filtering and aggregation (getRecent, getSummary, export)
 * - Start/stop lifecycle with automatic snapshot and flush timers
 * - Global singleton pattern (initTelemetry, getTelemetry, resetTelemetry)
 *
 * These tests verify:
 * - Disabled state: emit/snapshot return undefined, no buffer growth
 * - Ring buffer: FIFO eviction at capacity, total event tracking
 * - Event emission: UUID generation, timestamp, custom field preservation
 * - Process snapshots: memory and CPU metrics
 * - Filtering: by event type, account, timestamp, with limit
 * - Summary aggregation: request/error/throttle counts, latency/heap averages
 * - SQLite persistence: flush to DB, export with filters, metadata as JSON
 * - Timer lifecycle: start creates timers, stop clears them and flushes
 * - Singleton management: init replaces, reset clears
 *
 * HOW TO DEBUG
 * - Run a single test: npx vitest run -t "evicts oldest"
 * - Inspect ring buffer: add console.log(tc.buffer.map(e => e.event))
 * - SQLite tests create real temp DBs; check afterEach cleanup on failure
 *
 * RELATED FILES
 * - src/node/telemetry/collector.js — the implementation under test
 * - src/node/graph/client.js — emits graph.request / graph.error events
 * - src/node/config.js — OUTLOOK_CLI_TELEMETRY env var gating
 */
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import Database from 'better-sqlite3';
import { tmpdir } from 'os';
import { join } from 'path';
import { mkdtempSync, rmSync } from 'fs';
import {
  TelemetryCollector,
  getTelemetry,
  initTelemetry,
  resetTelemetry,
} from '../../../src/node/telemetry/collector.js';

// ── Disabled by default ──────────────────────────────────────────────────────────────────────────
// Telemetry is opt-in (OUTLOOK_CLI_TELEMETRY=1). When disabled, every public method must be a
// safe no-op so callers never need to guard with if-checks.

describe('TelemetryCollector: disabled state', () => {
  // WHY: emit() is called unconditionally in graph/client.js on every request. If it leaked an
  // entry into the buffer when disabled, memory would grow silently in production.
  it('emit() returns undefined when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    const result = tc.emit({ event: 'test' });
    expect(result).toBeUndefined();
    expect(tc.buffer).toHaveLength(0);
  });

  // WHY: snapshot() is called on a timer. Returning undefined (not throwing) lets callers skip
  // the result without try/catch.
  it('snapshot() returns undefined when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    const result = tc.snapshot();
    expect(result).toBeUndefined();
  });
});

// ── Ring buffer ──────────────────────────────────────────────────────────────────────────────────
// The buffer caps memory usage with FIFO eviction. Without this, a long-running watch session
// could accumulate unbounded events.

describe('TelemetryCollector: ring buffer', () => {
  // WHY: Verifies FIFO order — oldest event ('a') is evicted first, newest ('d') is kept. A
  // broken eviction order would corrupt getRecent() results.
  it('evicts oldest events when buffer is full', () => {
    const tc = new TelemetryCollector({ enabled: true, bufferSize: 3 });
    tc.emit({ event: 'a' });
    tc.emit({ event: 'b' });
    tc.emit({ event: 'c' });
    tc.emit({ event: 'd' });

    expect(tc.buffer).toHaveLength(3);
    expect(tc.buffer[0].event).toBe('b');
    expect(tc.buffer[2].event).toBe('d');
  });

  // WHY: Stress test with 20 events into a 5-slot buffer. Ensures the buffer never grows beyond
  // bufferSize even under sustained load — critical for the 1000-event default in production.
  it('retains exactly bufferSize events at capacity', () => {
    const size = 5;
    const tc = new TelemetryCollector({ enabled: true, bufferSize: size });
    for (let i = 0; i < 20; i++) {
      tc.emit({ event: `e${i}` });
    }
    expect(tc.buffer).toHaveLength(size);

    // Last 5 events: e15..e19
    expect(tc.buffer[0].event).toBe('e15');
    expect(tc.buffer[4].event).toBe('e19');
  });

  // WHY: _totalEvents is used by getSummary().totalEvents. If it were reset on eviction, summary
  // stats would under-report throughput.
  it('tracks _totalEvents across evictions', () => {
    const tc = new TelemetryCollector({ enabled: true, bufferSize: 2 });
    for (let i = 0; i < 10; i++) tc.emit({ event: 'x' });
    expect(tc._totalEvents).toBe(10);
    expect(tc.buffer).toHaveLength(2);
  });
});

// ── emit() ───────────────────────────────────────────────────────────────────────────────────────
// Each emitted event gets a UUID (for correlation across flush/export) and an ISO timestamp (for
// time-based filtering in getRecent).

describe('TelemetryCollector: emit()', () => {
  // WHY: The UUID and timestamp are auto-generated by emit(), not the caller. If either is
  // missing or malformed, flush() writes corrupt rows and getRecent({ since }) filtering breaks.
  it('returns entry with id and timestamp', () => {
    const tc = new TelemetryCollector({ enabled: true });
    const entry = tc.emit({ event: 'graph.request', durationMs: 42 });

    expect(entry).toBeDefined();
    expect(entry.id).toMatch(/^[0-9a-f-]{36}$/);
    expect(entry.timestamp).toBeDefined();
    expect(new Date(entry.timestamp).getTime()).not.toBeNaN();
    expect(entry.event).toBe('graph.request');
    expect(entry.durationMs).toBe(42);
  });

  // WHY: GraphClient passes arbitrary fields (graphEndpoint, graphStatusCode). emit() must spread
  // them onto the entry without dropping or renaming any — they're used for post-mortem analysis.
  it('preserves custom fields on the entry', () => {
    const tc = new TelemetryCollector({ enabled: true });
    const entry = tc.emit({
      event: 'graph.request',
      graphEndpoint: '/me/messages',
      graphStatusCode: 200,
    });
    expect(entry.graphEndpoint).toBe('/me/messages');
    expect(entry.graphStatusCode).toBe(200);
  });
});

// ── snapshot() ───────────────────────────────────────────────────────────────────────────────────
// Periodic process snapshots feed getSummary() heap averages and let operators spot memory leaks
// in long-running watch sessions.

describe('TelemetryCollector: snapshot()', () => {
  // WHY: Validates that snapshot() reads real process.memoryUsage() and process.cpuUsage()
  // values. If any field is NaN or missing, getSummary() averages would silently become NaN.
  it('captures process memory and CPU', () => {
    const tc = new TelemetryCollector({ enabled: true });
    const snap = tc.snapshot();

    expect(snap.event).toBe('process.snapshot');
    expect(snap.heapUsedMB).toBeGreaterThan(0);
    expect(snap.rssMB).toBeGreaterThan(0);
    expect(typeof snap.cpuUserMs).toBe('number');
    expect(typeof snap.cpuSystemMs).toBe('number');
    expect(snap.uptimeMs).toBeGreaterThanOrEqual(0);
  });
});

// ── getRecent() ──────────────────────────────────────────────────────────────────────────────────
// getRecent() is the primary query API for the CLI's `telemetry show` command. Filters must
// compose correctly (type + account + since).

describe('TelemetryCollector: getRecent()', () => {
  let tc;

  beforeEach(() => {
    tc = new TelemetryCollector({ enabled: true });
    tc.emit({ event: 'graph.request', account: 'work' });
    tc.emit({ event: 'graph.error', account: 'work' });
    tc.emit({ event: 'graph.request', account: 'personal' });
    tc.emit({ event: 'graph.throttle', account: 'work' });
  });

  // WHY: Baseline — no filters means "give me everything." If this fails, the filter logic is
  // incorrectly excluding events by default.
  it('returns all events without filters', () => {
    expect(tc.getRecent()).toHaveLength(4);
  });

  // WHY: Event-type filtering is used to isolate graph.request events for latency analysis,
  // separate from errors and throttles.
  it('filters by event type', () => {
    const result = tc.getRecent({ event: 'graph.request' });
    expect(result).toHaveLength(2);
    result.forEach(e => expect(e.event).toBe('graph.request'));
  });

  // WHY: Multi-account setups need per-account diagnostics. The filter must do exact match, not
  // substring (e.g., "work" ≠ "work-backup").
  it('filters by account', () => {
    const result = tc.getRecent({ account: 'personal' });
    expect(result).toHaveLength(1);
    expect(result[0].account).toBe('personal');
  });

  // WHY: Time-based filtering drives "show me the last 5 minutes" queries. Tests both past
  // (returns all) and future (returns none) cutoffs to catch off-by-one or timezone-naive
  // comparisons.
  it('filters by since timestamp', () => {
    // All events are from "now", so a cutoff in the past should return all
    const result = tc.getRecent({ since: new Date(Date.now() - 60000).toISOString() });
    expect(result).toHaveLength(4);

    // A cutoff in the future should return none
    const future = tc.getRecent({ since: new Date(Date.now() + 60000).toISOString() });
    expect(future).toHaveLength(0);
  });

  // WHY: The limit parameter caps output for CLI display. It must return the most-recent N events
  // (tail), not the oldest (head).
  it('limits results', () => {
    const result = tc.getRecent({ limit: 2 });
    expect(result).toHaveLength(2);

    // Should return the last 2 events
    expect(result[0].event).toBe('graph.request');
    expect(result[0].account).toBe('personal');
  });
});

// ── getSummary() ─────────────────────────────────────────────────────────────────────────────────
// getSummary() powers the `telemetry summary` CLI command, aggregating request counts, error
// rates, and heap stats into a single object.

describe('TelemetryCollector: getSummary()', () => {
  // WHY: End-to-end aggregation test — verifies that different event types are counted into the
  // correct buckets and that avgLatencyMs and avgHeapMB are arithmetic means, not sums or
  // last-value.
  it('correctly aggregates graph requests, errors, latencies', () => {
    const tc = new TelemetryCollector({ enabled: true });
    tc.emit({ event: 'graph.request', durationMs: 100 });
    tc.emit({ event: 'graph.request', durationMs: 200 });
    tc.emit({ event: 'graph.error' });
    tc.emit({ event: 'graph.throttle' });
    tc.emit({ event: 'process.snapshot', heapUsedMB: 50 });
    tc.emit({ event: 'process.snapshot', heapUsedMB: 80 });

    const summary = tc.getSummary();

    expect(summary.totalEvents).toBe(6);
    expect(summary.graphRequests).toBe(2);
    expect(summary.errors).toBe(1);
    expect(summary.throttles).toBe(1);
    expect(summary.avgLatencyMs).toBe(150);
    expect(summary.avgHeapMB).toBe(65);
    expect(summary.peakHeapMB).toBe(80);
    expect(summary.uptimeMs).toBeGreaterThanOrEqual(0);
  });

  // WHY: Division-by-zero guard. avgLatencyMs and avgHeapMB must return 0 (not NaN or Infinity)
  // when no events have been emitted.
  it('returns zeros when no events', () => {
    const tc = new TelemetryCollector({ enabled: true });
    const summary = tc.getSummary();
    expect(summary.totalEvents).toBe(0);
    expect(summary.avgLatencyMs).toBe(0);
    expect(summary.avgHeapMB).toBe(0);
    expect(summary.peakHeapMB).toBe(0);
  });
});

// ── SQLite flush and export ──────────────────────────────────────────────────────────────────────
// flush() batches in-memory events into SQLite for persistence across process restarts. export()
// reads them back with optional filters.

describe('TelemetryCollector: SQLite persistence', () => {
  let tempDir;
  let db;

  beforeEach(() => {
    tempDir = mkdtempSync(join(tmpdir(), 'telemetry-'));
    db = new Database(join(tempDir, 'telemetry.db'));
  });

  afterEach(() => {
    db.close();
    rmSync(tempDir, { recursive: true, force: true });
  });

  // WHY: Core persistence contract — events in _pendingWrites must land in the telemetry table
  // and the pending queue must be drained. Verifies column mapping (event → event, durationMs →
  // duration_ms).
  it('flush() persists events to database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request', durationMs: 42, account: 'work' });
    tc.emit({ event: 'graph.error', account: 'work' });
    expect(tc._pendingWrites).toHaveLength(2);

    tc.flush();
    expect(tc._pendingWrites).toHaveLength(0);

    const rows = db.prepare('SELECT * FROM telemetry').all();
    expect(rows).toHaveLength(2);
    expect(rows[0].event).toBe('graph.request');
    expect(rows[0].duration_ms).toBe(42);
    expect(rows[1].event).toBe('graph.error');
  });

  // WHY: flush() is called on a timer and on stop(). It must not throw or insert empty rows when
  // there's nothing to write.
  it('flush() is a no-op when no pending writes', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();
    tc.flush(); // should not throw
    const rows = db.prepare('SELECT * FROM telemetry').all();
    expect(rows).toHaveLength(0);
  });

  // WHY: export({ fromDb: true }) reads persisted events for cross-session analysis. Must return
  // flushed events, not the in-memory buffer (which may have been evicted by the ring buffer).
  it('export() with fromDb reads from database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request' });
    tc.emit({ event: 'graph.error' });
    tc.flush();

    const exported = tc.export({ fromDb: true });
    expect(exported).toHaveLength(2);
  });

  // WHY: Without fromDb, export() should return the live buffer — useful for quick diagnostics
  // without touching disk.
  it('export() without fromDb reads from buffer', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request' });
    tc.emit({ event: 'graph.error' });

    const exported = tc.export();
    expect(exported).toHaveLength(2);
  });

  // WHY: DB-side filtering avoids loading all rows into memory. Ensures the SQL WHERE clause is
  // correctly parameterized.
  it('export() filters by event from database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request' });
    tc.emit({ event: 'graph.error' });
    tc.flush();

    const exported = tc.export({ fromDb: true, event: 'graph.request' });
    expect(exported).toHaveLength(1);
    expect(exported[0].event).toBe('graph.request');
  });

  // WHY: SQL LIMIT clause prevents unbounded result sets when the telemetry DB has thousands of
  // rows from long-running sessions.
  it('export() limits results from database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    for (let i = 0; i < 10; i++) tc.emit({ event: 'graph.request' });
    tc.flush();

    const exported = tc.export({ fromDb: true, limit: 3 });
    expect(exported).toHaveLength(3);
  });

  // WHY: Arbitrary metadata (e.g., query params, page numbers) is stored as a JSON string column.
  // If serialization is broken, the metadata is silently lost on round-trip through SQLite.
  it('flush() persists metadata as JSON', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request', metadata: { query: 'inbox', page: 1 } });
    tc.flush();

    const row = db.prepare('SELECT metadata FROM telemetry').get();
    const parsed = JSON.parse(row.metadata);
    expect(parsed.query).toBe('inbox');
    expect(parsed.page).toBe(1);
  });
});

// ── start/stop ───────────────────────────────────────────────────────────────────────────────────
// start() launches periodic snapshot and flush timers. stop() must clear them AND flush pending
// writes to avoid data loss on shutdown.

describe('TelemetryCollector: start/stop', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  // WHY: Leaked timers keep the Node.js event loop alive, preventing graceful process exit.
  // start() must create them, stop() must clear.
  it('start() creates timers when enabled', () => {
    const tc = new TelemetryCollector({ enabled: true });
    tc.start();
    expect(tc._snapshotTimer).not.toBeNull();
    tc.stop();
    expect(tc._snapshotTimer).toBeNull();
  });

  // WHY: start() on a disabled collector must be a no-op — creating timers would waste CPU and
  // keep the process alive unnecessarily.
  it('start() does nothing when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    tc.start();
    expect(tc._snapshotTimer).toBeNull();
    expect(tc._flushTimer).toBeNull();
  });

  // WHY: The flush timer is only useful when a DB is provided. Without it, flush() has nowhere to
  // write. Both timers must be created.
  it('start() creates flush timer when db is provided', () => {
    const tempDir = mkdtempSync(join(tmpdir(), 'telemetry-'));
    const db = new Database(join(tempDir, 'telemetry.db'));
    try {
      const tc = new TelemetryCollector({ enabled: true, db });
      tc.start();
      expect(tc._flushTimer).not.toBeNull();
      expect(tc._snapshotTimer).not.toBeNull();
      tc.stop();
    } finally {
      db.close();
      rmSync(tempDir, { recursive: true, force: true });
    }
  });

  // WHY: stop() must flush before clearing timers — otherwise events emitted between the last
  // flush and shutdown are lost. Verifies the pending queue is drained and events appear in
  // SQLite.
  it('stop() flushes pending events when db is present', () => {
    const tempDir = mkdtempSync(join(tmpdir(), 'telemetry-'));
    const db = new Database(join(tempDir, 'telemetry.db'));
    try {
      const tc = new TelemetryCollector({ enabled: true, db });
      tc._ensureTable();
      tc.emit({ event: 'graph.request' });
      expect(tc._pendingWrites).toHaveLength(1);

      tc.stop();
      expect(tc._pendingWrites).toHaveLength(0);

      const rows = db.prepare('SELECT * FROM telemetry').all();
      expect(rows).toHaveLength(1);
    } finally {
      db.close();
      rmSync(tempDir, { recursive: true, force: true });
    }
  });
});

// ── Global singleton ─────────────────────────────────────────────────────────────────────────────
// The singleton pattern lets any module call getTelemetry() without passing a collector instance.
// Tests must resetTelemetry() to avoid cross-test contamination.

describe('TelemetryCollector: global singleton', () => {
  afterEach(() => {
    resetTelemetry();
  });

  // WHY: Multiple modules calling getTelemetry() must receive the exact same instance so events
  // aren't split across collectors. Default singleton must be disabled (opt-in telemetry).
  it('getTelemetry() returns the same instance', () => {
    const a = getTelemetry();
    const b = getTelemetry();
    expect(a).toBe(b);
    expect(a.enabled).toBe(false);
  });

  // WHY: initTelemetry() is called at CLI startup when OUTLOOK_CLI_TELEMETRY=1. It must replace
  // the default disabled instance so subsequent getTelemetry() calls return the enabled one.
  it('initTelemetry() replaces the singleton', () => {
    const a = getTelemetry();
    const b = initTelemetry({ enabled: true });
    expect(b).not.toBe(a);
    expect(b.enabled).toBe(true);
    expect(getTelemetry()).toBe(b);
    b.stop();
  });

  // WHY: resetTelemetry() is used in test teardown (afterEach above). It must return the
  // singleton to its default disabled state so other test suites don't inherit an enabled
  // collector with stale data.
  it('resetTelemetry() clears the singleton', () => {
    initTelemetry({ enabled: true });
    const tc = getTelemetry();
    expect(tc.enabled).toBe(true);
    tc.stop();

    resetTelemetry();
    const fresh = getTelemetry();
    expect(fresh.enabled).toBe(false);
    expect(fresh).not.toBe(tc);
  });
});
