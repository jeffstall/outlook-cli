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
 * Related: src/node/graph/client.js (emits graph.request events)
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

// ── Disabled by default ──

describe('TelemetryCollector: disabled state', () => {
  it('emit() returns undefined when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    const result = tc.emit({ event: 'test' });
    expect(result).toBeUndefined();
    expect(tc.buffer).toHaveLength(0);
  });

  it('snapshot() returns undefined when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    const result = tc.snapshot();
    expect(result).toBeUndefined();
  });
});

// ── Ring buffer ──

describe('TelemetryCollector: ring buffer', () => {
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

  it('tracks _totalEvents across evictions', () => {
    const tc = new TelemetryCollector({ enabled: true, bufferSize: 2 });
    for (let i = 0; i < 10; i++) tc.emit({ event: 'x' });
    expect(tc._totalEvents).toBe(10);
    expect(tc.buffer).toHaveLength(2);
  });
});

// ── emit() ──

describe('TelemetryCollector: emit()', () => {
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

// ── snapshot() ──

describe('TelemetryCollector: snapshot()', () => {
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

// ── getRecent() ──

describe('TelemetryCollector: getRecent()', () => {
  let tc;

  beforeEach(() => {
    tc = new TelemetryCollector({ enabled: true });
    tc.emit({ event: 'graph.request', account: 'work' });
    tc.emit({ event: 'graph.error', account: 'work' });
    tc.emit({ event: 'graph.request', account: 'personal' });
    tc.emit({ event: 'graph.throttle', account: 'work' });
  });

  it('returns all events without filters', () => {
    expect(tc.getRecent()).toHaveLength(4);
  });

  it('filters by event type', () => {
    const result = tc.getRecent({ event: 'graph.request' });
    expect(result).toHaveLength(2);
    result.forEach(e => expect(e.event).toBe('graph.request'));
  });

  it('filters by account', () => {
    const result = tc.getRecent({ account: 'personal' });
    expect(result).toHaveLength(1);
    expect(result[0].account).toBe('personal');
  });

  it('filters by since timestamp', () => {
    // All events are from "now", so a cutoff in the past should return all
    const result = tc.getRecent({ since: new Date(Date.now() - 60000).toISOString() });
    expect(result).toHaveLength(4);

    // A cutoff in the future should return none
    const future = tc.getRecent({ since: new Date(Date.now() + 60000).toISOString() });
    expect(future).toHaveLength(0);
  });

  it('limits results', () => {
    const result = tc.getRecent({ limit: 2 });
    expect(result).toHaveLength(2);
    // Should return the last 2 events
    expect(result[0].event).toBe('graph.request');
    expect(result[0].account).toBe('personal');
  });
});

// ── getSummary() ──

describe('TelemetryCollector: getSummary()', () => {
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

  it('returns zeros when no events', () => {
    const tc = new TelemetryCollector({ enabled: true });
    const summary = tc.getSummary();
    expect(summary.totalEvents).toBe(0);
    expect(summary.avgLatencyMs).toBe(0);
    expect(summary.avgHeapMB).toBe(0);
    expect(summary.peakHeapMB).toBe(0);
  });
});

// ── SQLite flush and export ──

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

  it('flush() is a no-op when no pending writes', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();
    tc.flush(); // should not throw
    const rows = db.prepare('SELECT * FROM telemetry').all();
    expect(rows).toHaveLength(0);
  });

  it('export() with fromDb reads from database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request' });
    tc.emit({ event: 'graph.error' });
    tc.flush();

    const exported = tc.export({ fromDb: true });
    expect(exported).toHaveLength(2);
  });

  it('export() without fromDb reads from buffer', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    tc.emit({ event: 'graph.request' });
    tc.emit({ event: 'graph.error' });

    const exported = tc.export();
    expect(exported).toHaveLength(2);
  });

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

  it('export() limits results from database', () => {
    const tc = new TelemetryCollector({ enabled: true, db });
    tc._ensureTable();

    for (let i = 0; i < 10; i++) tc.emit({ event: 'graph.request' });
    tc.flush();

    const exported = tc.export({ fromDb: true, limit: 3 });
    expect(exported).toHaveLength(3);
  });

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

// ── start/stop ──

describe('TelemetryCollector: start/stop', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('start() creates timers when enabled', () => {
    const tc = new TelemetryCollector({ enabled: true });
    tc.start();
    expect(tc._snapshotTimer).not.toBeNull();
    tc.stop();
    expect(tc._snapshotTimer).toBeNull();
  });

  it('start() does nothing when disabled', () => {
    const tc = new TelemetryCollector({ enabled: false });
    tc.start();
    expect(tc._snapshotTimer).toBeNull();
    expect(tc._flushTimer).toBeNull();
  });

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

// ── Global singleton ──

describe('TelemetryCollector: global singleton', () => {
  afterEach(() => {
    resetTelemetry();
  });

  it('getTelemetry() returns the same instance', () => {
    const a = getTelemetry();
    const b = getTelemetry();
    expect(a).toBe(b);
    expect(a.enabled).toBe(false);
  });

  it('initTelemetry() replaces the singleton', () => {
    const a = getTelemetry();
    const b = initTelemetry({ enabled: true });
    expect(b).not.toBe(a);
    expect(b.enabled).toBe(true);
    expect(getTelemetry()).toBe(b);
    b.stop();
  });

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
