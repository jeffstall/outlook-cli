/**
 * Telemetry collector for diagnostic instrumentation.
 * Provides an in-memory ring buffer, optional SQLite persistence,
 * and process snapshot sampling.
 *
 * Disabled by default. Enable via --telemetry flag or OUTLOOK_CLI_TELEMETRY=1.
 */
import { randomUUID } from 'crypto';

const DEFAULT_BUFFER_SIZE = 1000;
const DEFAULT_FLUSH_INTERVAL_MS = 5000;
const DEFAULT_SNAPSHOT_INTERVAL_MS = 60000;

export class TelemetryCollector {
  constructor(options = {}) {
    this.enabled = options.enabled ?? false;
    this.bufferSize = options.bufferSize ?? DEFAULT_BUFFER_SIZE;
    this.buffer = [];  // Ring buffer — oldest events evicted first
    this.db = options.db ?? null;  // Optional SQLite database instance
    this.flushIntervalMs = options.flushIntervalMs ?? DEFAULT_FLUSH_INTERVAL_MS;
    this.snapshotIntervalMs = options.snapshotIntervalMs ?? DEFAULT_SNAPSHOT_INTERVAL_MS;
    this._flushTimer = null;
    this._snapshotTimer = null;
    this._pendingWrites = [];
    this._startTime = Date.now();
    this._totalEvents = 0;
  }

  /** Start periodic flush and snapshot timers */
  start() {
    if (!this.enabled) return;
    if (this.db) {
      this._ensureTable();
      this._flushTimer = setInterval(() => this.flush(), this.flushIntervalMs);
      this._flushTimer.unref?.();
    }
    this._snapshotTimer = setInterval(() => this.snapshot(), this.snapshotIntervalMs);
    this._snapshotTimer.unref?.();
  }

  /** Stop timers and flush pending events */
  stop() {
    if (this._flushTimer) { clearInterval(this._flushTimer); this._flushTimer = null; }
    if (this._snapshotTimer) { clearInterval(this._snapshotTimer); this._snapshotTimer = null; }
    if (this.db && this._pendingWrites.length > 0) this.flush();
  }

  /** Record a telemetry event */
  emit(event) {
    if (!this.enabled) return;
    const entry = {
      id: randomUUID(),
      timestamp: new Date().toISOString(),
      ...event,
    };

    // Ring buffer: add to end, evict from front if over capacity
    this.buffer.push(entry);
    if (this.buffer.length > this.bufferSize) {
      this.buffer.shift();
    }
    this._totalEvents++;
    if (this.db) {
      this._pendingWrites.push(entry);
    }
    return entry;
  }

  /** Take a process resource snapshot */
  snapshot() {
    const mem = process.memoryUsage();
    const cpu = process.cpuUsage();
    return this.emit({
      event: 'process.snapshot',
      heapUsedMB: Math.round(mem.heapUsed / 1024 / 1024 * 100) / 100,
      rssMB: Math.round(mem.rss / 1024 / 1024 * 100) / 100,
      cpuUserMs: Math.round(cpu.user / 1000),
      cpuSystemMs: Math.round(cpu.system / 1000),
      uptimeMs: Date.now() - this._startTime,
    });
  }

  /** Flush pending events to SQLite */
  flush() {
    if (!this.db || this._pendingWrites.length === 0) return;
    const stmt = this.db.prepare(`
      INSERT INTO telemetry (id, correlation_id, timestamp, event, account,
        duration_ms, wait_ms, heap_used_mb, rss_mb, cpu_user_ms, cpu_system_ms,
        graph_endpoint, graph_status_code, graph_throttled, graph_retry_count,
        graph_page_count, graph_item_count, graph_bytes_received,
        sqlite_rows_affected, sqlite_query_ms,
        watch_job_id, watch_cycle_number, watch_schedule_drift_ms, metadata)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    const tx = this.db.transaction((events) => {
      for (const e of events) {
        // Pack extra fields into metadata that aren't in the schema
        const extra = { ...e.metadata };
        if (e.graphMethod) extra.graphMethod = e.graphMethod;
        if (e.command) extra.command = e.command;
        if (e.success !== undefined) extra.success = e.success;
        const metadataJson = Object.keys(extra).length > 0 ? JSON.stringify(extra) : null;

        stmt.run(
          e.id, e.correlationId ?? null, e.timestamp, e.event, e.account ?? null,
          e.durationMs ?? null, e.waitMs ?? null, e.heapUsedMB ?? null, e.rssMB ?? null,
          e.cpuUserMs ?? null, e.cpuSystemMs ?? null,
          e.graphEndpoint ?? null, e.graphStatusCode ?? null, e.graphThrottled ? 1 : 0,
          e.graphRetryCount ?? null, e.graphPageCount ?? null, e.graphItemCount ?? null,
          e.graphBytesReceived ?? null,
          e.sqliteRowsAffected ?? null, e.sqliteQueryMs ?? null,
          e.watchJobId ?? null, e.watchCycleNumber ?? null, e.watchScheduleDriftMs ?? null,
          metadataJson
        );
      }
    });
    tx(this._pendingWrites);
    this._pendingWrites = [];
  }

  /** Get recent events from ring buffer, optionally filtered */
  getRecent(options = {}) {
    let events = [...this.buffer];
    if (options.event) events = events.filter(e => e.event === options.event);
    if (options.account) events = events.filter(e => e.account === options.account);
    if (options.since) {
      const cutoff = new Date(options.since).getTime();
      events = events.filter(e => new Date(e.timestamp).getTime() >= cutoff);
    }
    if (options.limit) events = events.slice(-options.limit);
    return events;
  }

  /** Get summary statistics */
  getSummary(sinceMs = 86400000) {
    const cutoff = new Date(Date.now() - sinceMs).toISOString();
    const events = this.buffer.filter(e => e.timestamp >= cutoff);

    const graphRequests = events.filter(e => e.event === 'graph.request');
    const errors = events.filter(e => e.event === 'graph.error');
    const throttles = events.filter(e => e.event === 'graph.throttle');
    const snapshots = events.filter(e => e.event === 'process.snapshot');

    return {
      totalEvents: events.length,
      graphRequests: graphRequests.length,
      errors: errors.length,
      throttles: throttles.length,
      avgLatencyMs: graphRequests.length > 0
        ? Math.round(graphRequests.reduce((sum, e) => sum + (e.durationMs || 0), 0) / graphRequests.length)
        : 0,
      avgHeapMB: snapshots.length > 0
        ? Math.round(snapshots.reduce((sum, e) => sum + (e.heapUsedMB || 0), 0) / snapshots.length * 100) / 100
        : 0,
      peakHeapMB: snapshots.length > 0
        ? Math.max(...snapshots.map(e => e.heapUsedMB || 0))
        : 0,
      uptimeMs: Date.now() - this._startTime,
    };
  }

  /** Export events as JSON array */
  export(options = {}) {
    if (this.db && options.fromDb) {
      let sql = 'SELECT * FROM telemetry WHERE 1=1';
      const params = [];
      if (options.since) { sql += ' AND timestamp >= ?'; params.push(options.since); }
      if (options.event) { sql += ' AND event = ?'; params.push(options.event); }
      sql += ' ORDER BY timestamp DESC';
      if (options.limit) { sql += ' LIMIT ?'; params.push(options.limit); }
      const rows = this.db.prepare(sql).all(...params);

      // Map snake_case DB columns to camelCase JS properties
      return rows.map(r => {
        const meta = r.metadata ? JSON.parse(r.metadata) : {};
        return {
          id: r.id, timestamp: r.timestamp, event: r.event, account: r.account,
          correlationId: r.correlation_id, durationMs: r.duration_ms, waitMs: r.wait_ms,
          heapUsedMB: r.heap_used_mb, rssMB: r.rss_mb,
          cpuUserMs: r.cpu_user_ms, cpuSystemMs: r.cpu_system_ms,
          graphEndpoint: r.graph_endpoint,
          graphMethod: meta.graphMethod ?? null,
          graphStatusCode: r.graph_status_code, graphThrottled: !!r.graph_throttled,
          graphRetryCount: r.graph_retry_count, graphPageCount: r.graph_page_count,
          graphItemCount: r.graph_item_count, graphBytesReceived: r.graph_bytes_received,
          command: meta.command ?? null, success: meta.success ?? null,
          metadata: meta,
        };
      });
    }
    return this.getRecent(options);
  }

  _ensureTable() {
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS telemetry (
        id TEXT PRIMARY KEY,
        correlation_id TEXT,
        timestamp TEXT NOT NULL,
        event TEXT NOT NULL,
        account TEXT,
        duration_ms INTEGER,
        wait_ms INTEGER DEFAULT 0,
        heap_used_mb REAL,
        rss_mb REAL,
        cpu_user_ms INTEGER,
        cpu_system_ms INTEGER,
        graph_endpoint TEXT,
        graph_status_code INTEGER,
        graph_throttled INTEGER DEFAULT 0,
        graph_retry_count INTEGER DEFAULT 0,
        graph_page_count INTEGER,
        graph_item_count INTEGER,
        graph_bytes_received INTEGER,
        sqlite_rows_affected INTEGER,
        sqlite_query_ms INTEGER,
        watch_job_id TEXT,
        watch_cycle_number INTEGER,
        watch_schedule_drift_ms INTEGER,
        metadata TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_telemetry_event ON telemetry(event);
      CREATE INDEX IF NOT EXISTS idx_telemetry_timestamp ON telemetry(timestamp);
      CREATE INDEX IF NOT EXISTS idx_telemetry_account ON telemetry(account);
      CREATE INDEX IF NOT EXISTS idx_telemetry_correlation ON telemetry(correlation_id);
    `);
  }
}

// Global singleton — disabled by default
let _instance = null;

export function getTelemetry() {
  if (!_instance) {
    _instance = new TelemetryCollector({ enabled: false });
  }
  return _instance;
}

export function initTelemetry(options = {}) {
  _instance = new TelemetryCollector({
    enabled: options.enabled ?? (process.env.OUTLOOK_CLI_TELEMETRY === '1'),
    ...options,
  });
  _instance.start();
  return _instance;
}

export function resetTelemetry() {
  if (_instance) _instance.stop();
  _instance = null;
}
