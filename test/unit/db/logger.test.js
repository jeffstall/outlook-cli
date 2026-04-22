/**
 * Operation Logger Tests — SQLite-backed audit trail for CLI operations
 *
 * PURPOSE:
 *   Validates the operation logging subsystem that records every CLI command
 *   invocation (mail send, calendar list, etc.) into a local SQLite database.
 *   This audit trail powers `outlook-cli log` commands for debugging, usage
 *   analytics, and operational forensics.
 *
 * WHAT'S TESTED:
 *   - Database bootstrap: required tables, WAL mode, schema versioning
 *   - Full operation lifecycle: start → complete/fail with duration tracking
 *   - Query capabilities: list/filter/search/compact/stats aggregation
 *   - Correlation IDs: auto-generation and explicit linking of related ops
 *   - Parent-child relationships: watch → delta sync hierarchies
 *   - Migration hardening: fresh-run, idempotent re-run, downgrade detection
 *
 * HOW TO DEBUG:
 *   Each test creates a real SQLite database in a temp directory (cleaned up
 *   in afterEach). To inspect a failing test's database, comment out the
 *   rmSync in afterEach and check the logged tempDir path. Use
 *   `sqlite3 <path> ".tables"` and `sqlite3 <path> ".schema operations"`
 *   to inspect the schema directly.
 *
 * RELATED FILES:
 *   - src/node/db/database.js   — schema creation, migrations, getDatabaseAt()
 *   - src/node/db/logger.js     — startOperation, completeOperation, etc.
 *   - src/node/cli/log.js       — CLI commands that query these logs
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import Database from 'better-sqlite3';
import { getDatabaseAt, CURRENT_SCHEMA_VERSION } from '../../../src/node/db/database.js';
import {
  startOperation,
  completeOperation,
  failOperation,
  getOperation,
  listOperations,
  getChildOperations,
  searchOperations,
  compactOperations,
  getStats,
} from '../../../src/node/db/logger.js';
import { join } from 'path';
import { mkdtempSync, rmSync } from 'fs';
import { tmpdir } from 'os';

let db;
let tempDir;

beforeEach(() => {
  tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-test-'));
  db = getDatabaseAt(join(tempDir, 'test.db'));
});

afterEach(() => {
  db.close();
  rmSync(tempDir, { recursive: true, force: true });
});

// ── Database Creation ────────────────────────────────────────────────
// Verifies that getDatabaseAt() bootstraps a usable database with the
// correct schema, journal mode, and version tracking on first open.

describe('database creation', () => {
  // WHY: The CLI depends on four tables existing before any operation can
  // be logged. A missing table means silent data loss or crashes.
  it('should create tables', () => {
    const tables = db.prepare(
      "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"
    ).all().map(r => r.name);
    expect(tables).toContain('operations');
    expect(tables).toContain('delta_state');
    expect(tables).toContain('cache_metadata');
    expect(tables).toContain('schema_version');
  });

  // WHY: WAL mode allows concurrent reads during writes — critical because
  // watch mode logs operations while the CLI may be querying the log.
  it('should enable WAL mode', () => {
    const mode = db.pragma('journal_mode', { simple: true });
    expect(mode).toBe('wal');
  });

  // WHY: Schema version drives the migration system. If it's wrong, future
  // upgrades may skip migrations or re-run already-applied ones.
  it('should track schema version', () => {
    const version = db.prepare('SELECT MAX(version) as v FROM schema_version').get();
    expect(version.v).toBe(CURRENT_SCHEMA_VERSION);
  });

  // WHY: migrated_at timestamps let operators diagnose when a migration ran,
  // which matters when troubleshooting schema-related issues in the field.
  it('should record migrated_at timestamp', () => {
    const row = db.prepare('SELECT migrated_at FROM schema_version WHERE version = 1').get();
    expect(row.migrated_at).toBeTruthy();

    // Should be a valid ISO 8601 date
    expect(new Date(row.migrated_at).toISOString()).toBe(row.migrated_at);
  });

  // WHY: The CLI opens the DB on every invocation. If re-opening an existing
  // DB throws or corrupts data, every subsequent command after the first fails.
  it('should be idempotent on re-run', () => {
    // Opening a second DB at the same path should not fail
    const db2 = getDatabaseAt(join(tempDir, 'test.db'));
    const version = db2.prepare('SELECT MAX(version) as v FROM schema_version').get();
    expect(version.v).toBe(CURRENT_SCHEMA_VERSION);
    db2.close();
  });
});

// ── startOperation ───────────────────────────────────────────────────
// Tests the entry point of the operation lifecycle — creating a log row
// with a unique ID, account binding, and optional parent linkage.

describe('startOperation', () => {
  // WHY: Every operation needs a globally unique ID so that completeOperation
  // and failOperation can reference it. UUID format is validated to catch
  // regressions in the ID generation path.
  it('should create a record with UUID and started status', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    expect(id).toMatch(/^[0-9a-f-]{36}$/);

    const op = getOperation(id, db);
    expect(op.account).toBe('work@example.com');
    expect(op.command).toBe('mail inbox');
    expect(op.operation).toBe('GET /me/messages');
    expect(op.status).toBe('started');
    expect(op.started_at).toBeTruthy();
    expect(op.parent_id).toBeNull();
  });

  // WHY: request_summary stores arbitrary query parameters as JSON so that
  // searchOperations can find ops by their payload (e.g., folder name).
  // Broken serialization would silently lose diagnostic data.
  it('should store request summary as JSON', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', { top: 25 }, null, db);
    const op = getOperation(id, db);
    expect(JSON.parse(op.request_summary)).toEqual({ top: 25 });
  });

  // WHY: Watch mode spawns child delta-sync operations under a parent watch
  // operation. parent_id linking enables getChildOperations to reconstruct
  // the tree for debugging watch cycles.
  it('should link parent operation', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const childId = startOperation('work@example.com', 'delta sync', 'GET /me/messages/delta', null, parentId, db);
    const child = getOperation(childId, db);
    expect(child.parent_id).toBe(parentId);
  });
});

// ── completeOperation ────────────────────────────────────────────────
// Validates the success path of the operation lifecycle — marking ops as
// completed and recording timing data for performance analysis.

describe('completeOperation', () => {
  // WHY: duration_ms is computed from started_at to completed_at. If either
  // timestamp is missing or the subtraction is wrong, getStats.avgDurationMs
  // reports incorrect performance data.
  it('should update status and set completed_at and duration_ms', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    completeOperation(id, { count: 10 }, db);

    const op = getOperation(id, db);
    expect(op.status).toBe('completed');
    expect(op.completed_at).toBeTruthy();
    expect(op.duration_ms).toBeGreaterThanOrEqual(0);
    expect(JSON.parse(op.response_summary)).toEqual({ count: 10 });
  });

  // WHY: Not all commands produce meaningful response data (e.g., delete).
  // A null response_summary must not crash or store "null" as a string.
  it('should work without response summary', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    completeOperation(id, null, db);
    const op = getOperation(id, db);
    expect(op.status).toBe('completed');
    expect(op.response_summary).toBeNull();
  });
});

// ── failOperation ────────────────────────────────────────────────────
// Tests the failure path — error capture must preserve diagnostic details
// for post-mortem debugging via `outlook-cli log search`.

describe('failOperation', () => {
  // WHY: Error objects carry both message and stack. Losing the stack trace
  // makes it impossible to diagnose where a Graph API call failed.
  it('should store error message and stack', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const error = new Error('Network timeout');
    failOperation(id, error, db);

    const op = getOperation(id, db);
    expect(op.status).toBe('failed');
    expect(op.error_message).toBe('Network timeout');
    expect(op.error_stack).toContain('Network timeout');
    expect(op.completed_at).toBeTruthy();
    expect(op.duration_ms).toBeGreaterThanOrEqual(0);
  });

  // WHY: Some callers throw plain strings (e.g., `throw 'something'`).
  // failOperation must not crash on non-Error values — it should store the
  // string message and accept a null stack gracefully.
  it('should handle string errors', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    failOperation(id, 'something went wrong', db);
    const op = getOperation(id, db);
    expect(op.error_message).toBe('something went wrong');
    expect(op.error_stack).toBeNull();
  });
});

// ── listOperations ───────────────────────────────────────────────────
// Validates the query interface used by `outlook-cli log list`. Each filter
// dimension is tested independently to catch broken WHERE clause generation.

describe('listOperations', () => {
  beforeEach(() => {
    startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    startOperation('work@example.com', 'mail send', 'POST /me/sendMail', null, null, db);
    startOperation('personal@example.com', 'cal list', 'GET /me/events', null, null, db);
  });

  // WHY: Baseline — with no filters, all operations must be returned.
  // Catches bugs where an empty filter object accidentally adds constraints.
  it('should return all operations', () => {
    const ops = listOperations({}, db);
    expect(ops).toHaveLength(3);
  });

  // WHY: Multi-account users need to scope log output to a single account.
  // An exact-match filter on account prevents cross-account data leakage.
  it('should filter by account', () => {
    const ops = listOperations({ account: 'work@example.com' }, db);
    expect(ops).toHaveLength(2);
  });

  // WHY: Command filtering uses LIKE so `mail` matches both `mail inbox`
  // and `mail send`. This partial-match behavior is intentional for the CLI.
  it('should filter by command', () => {
    const ops = listOperations({ command: 'mail' }, db);
    expect(ops).toHaveLength(2);
  });

  // WHY: Status filtering lets users see only failed or only started ops.
  // This test completes one op and confirms only it appears with status filter.
  it('should filter by status', () => {
    const id = startOperation('work@example.com', 'test', 'test', null, null, db);
    completeOperation(id, null, db);
    const ops = listOperations({ status: 'completed' }, db);
    expect(ops).toHaveLength(1);
  });

  // WHY: Without a working top/limit, `log list` could dump thousands of
  // rows to the terminal, making the CLI unusable on long-lived databases.
  it('should respect top limit', () => {
    const ops = listOperations({ top: 2 }, db);
    expect(ops).toHaveLength(2);
  });
});

// ── getChildOperations ───────────────────────────────────────────────
// Tests parent→child traversal used to inspect watch-mode delta cycles.

describe('getChildOperations', () => {
  // WHY: Watch mode logs each delta sync as a child of the watch op.
  // Ordering by started_at lets the CLI display cycles chronologically
  // so operators can trace timing issues across sync iterations.
  it('should return children ordered by started_at', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const child1 = startOperation('work@example.com', 'delta', 'delta sync 1', null, parentId, db);
    const child2 = startOperation('work@example.com', 'delta', 'delta sync 2', null, parentId, db);

    const children = getChildOperations(parentId, db);
    expect(children).toHaveLength(2);
    expect(children[0].id).toBe(child1);
    expect(children[1].id).toBe(child2);
  });

  // WHY: A standalone operation (no children) must return an empty array,
  // not null or undefined, so callers can safely iterate without guards.
  it('should return empty array when no children', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const children = getChildOperations(parentId, db);
    expect(children).toHaveLength(0);
  });
});

// ── searchOperations ─────────────────────────────────────────────────
// Tests full-text search across multiple columns. Each test targets a
// different column to ensure the LIKE clauses cover all searchable fields.

describe('searchOperations', () => {
  // WHY: Users run `log search inbox` to find commands they typed. The
  // command column is the most intuitive search target.
  it('should find matches in command', () => {
    startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const results = searchOperations('inbox', 50, db);
    expect(results).toHaveLength(1);
  });

  // WHY: The operation column stores the Graph API endpoint path. Searching
  // for "messages" should match GET /me/messages even if the command name
  // doesn't contain that word.
  it('should find matches in operation', () => {
    startOperation('work@example.com', 'test', 'GET /me/messages', null, null, db);
    const results = searchOperations('messages', 50, db);
    expect(results).toHaveLength(1);
  });

  // WHY: Searching by error text is the primary way to find all operations
  // that failed with a specific error (e.g., "timeout") across accounts.
  it('should find matches in error_message', () => {
    const id = startOperation('work@example.com', 'test', 'test op', null, null, db);
    failOperation(id, new Error('timeout occurred'), db);
    const results = searchOperations('timeout', 50, db);
    expect(results).toHaveLength(1);
  });

  // WHY: request_summary is stored as serialized JSON. The search must
  // match inside the JSON string so users can find ops by parameter values
  // like folder names or query filters.
  it('should find matches in request_summary', () => {
    startOperation('work@example.com', 'test', 'test op', { folder: 'Drafts' }, null, db);
    const results = searchOperations('Drafts', 50, db);
    expect(results).toHaveLength(1);
  });
});

// ── compactOperations ────────────────────────────────────────────────
// Tests log rotation via date-based pruning. Without compaction, the DB
// grows unbounded on long-running systems.

describe('compactOperations', () => {
  // WHY: The cutoff date drives a DELETE WHERE started_at < cutoff. This
  // test uses a far-future date to verify all rows are purged and the
  // return value accurately reports the deletion count.
  it('should delete old entries and return count', () => {
    startOperation('work@example.com', 'old', 'old op', null, null, db);
    startOperation('work@example.com', 'new', 'new op', null, null, db);

    // Delete everything before far future — should remove all
    const deleted = compactOperations('2099-01-01', db);
    expect(deleted).toBe(2);

    const remaining = listOperations({}, db);
    expect(remaining).toHaveLength(0);
  });

  // WHY: A past cutoff must not delete recent entries. This guards against
  // off-by-one or wrong comparison direction in the SQL WHERE clause.
  it('should not delete entries after the cutoff date', () => {
    startOperation('work@example.com', 'recent', 'recent op', null, null, db);

    // Delete everything before 2000 — should remove nothing
    const deleted = compactOperations('2000-01-01', db);
    expect(deleted).toBe(0);

    const remaining = listOperations({}, db);
    expect(remaining).toHaveLength(1);
  });
});

// ── getStats ─────────────────────────────────────────────────────────
// Tests the aggregation query behind `outlook-cli log stats`. These
// summaries help users identify flaky accounts or slow commands.

describe('getStats', () => {
  // WHY: Stats aggregate across completed and failed ops with grouping by
  // command and account. This test verifies all dimensions in one scenario
  // to catch JOIN or GROUP BY regressions.
  it('should return correct totals and grouped counts', () => {
    const id1 = startOperation('work@example.com', 'mail inbox', 'op1', null, null, db);
    const id2 = startOperation('work@example.com', 'mail send', 'op2', null, null, db);
    const id3 = startOperation('personal@example.com', 'cal list', 'op3', null, null, db);

    completeOperation(id1, null, db);
    completeOperation(id2, null, db);
    failOperation(id3, new Error('fail'), db);

    const stats = getStats(db);
    expect(stats.total).toBe(3);
    expect(stats.completed).toBe(2);
    expect(stats.failed).toBe(1);
    expect(stats.avgDurationMs).toBeGreaterThanOrEqual(0);
    expect(stats.byCommand).toHaveLength(3);
    expect(stats.byAccount).toHaveLength(2);
  });

  // WHY: On first run (or after full compaction), the DB is empty. Stats
  // must return zeroes and nulls — not throw or return undefined — so the
  // CLI can render a "no data" message gracefully.
  it('should handle empty database', () => {
    const stats = getStats(db);
    expect(stats.total).toBe(0);
    expect(stats.completed).toBe(0);
    expect(stats.failed).toBe(0);
    expect(stats.avgDurationMs).toBeNull();
    expect(stats.byCommand).toHaveLength(0);
    expect(stats.byAccount).toHaveLength(0);
  });
});

// ── correlation_id ───────────────────────────────────────────────────
// Validates correlation IDs that tie together logically related operations
// (e.g., a batch send that spawns multiple Graph API calls).

describe('correlation_id', () => {
  // WHY: When no correlation_id is supplied, the logger must auto-generate
  // a UUID so every operation is always correlatable — callers should never
  // see a null correlation_id.
  it('should auto-generate a correlation_id when not provided', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const op = getOperation(id, db);
    expect(op.correlation_id).toMatch(/^[0-9a-f-]{36}$/);
  });

  // WHY: External systems (e.g., watch-mode job configs) may supply their
  // own correlation ID. The logger must store it verbatim, not overwrite
  // it with an auto-generated UUID.
  it('should use provided correlation_id', () => {
    const corrId = 'custom-correlation-123';
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db, corrId);
    const op = getOperation(id, db);
    expect(op.correlation_id).toBe(corrId);
  });

  // WHY: The primary use case for explicit correlation IDs is grouping
  // multiple operations that belong to the same logical workflow. Both ops
  // must share the exact same value so a query can retrieve the full set.
  it('should allow linking related operations via correlation_id', () => {
    const corrId = 'shared-correlation';
    const id1 = startOperation('work@example.com', 'mail inbox', 'op1', null, null, db, corrId);
    const id2 = startOperation('work@example.com', 'mail fetch', 'op2', null, null, db, corrId);

    const op1 = getOperation(id1, db);
    const op2 = getOperation(id2, db);
    expect(op1.correlation_id).toBe(corrId);
    expect(op2.correlation_id).toBe(corrId);
  });
});

// ── Migration Hardening ──────────────────────────────────────────────
// Guards the schema migration system against real-world upgrade scenarios:
// fresh installs, version bumps, and accidental downgrades.

describe('migration hardening', () => {
  // WHY: A fresh database must apply every migration from v1 to
  // CURRENT_SCHEMA_VERSION. If any migration is skipped, tables or columns
  // will be missing and the CLI will crash on first use.
  it('should run all migrations on fresh database', () => {
    const freshDb = getDatabaseAt(join(tempDir, 'fresh.db'));
    const versions = freshDb.prepare('SELECT version, migrated_at FROM schema_version ORDER BY version').all();
    expect(versions).toHaveLength(CURRENT_SCHEMA_VERSION);
    for (let i = 0; i < versions.length; i++) {
      expect(versions[i].version).toBe(i + 1);
      expect(versions[i].migrated_at).toBeTruthy();
    }
    freshDb.close();
  });

  // WHY: Every CLI invocation re-opens the DB and runs getDatabaseAt().
  // Already-applied migrations must be skipped — re-running CREATE TABLE
  // without IF NOT EXISTS would throw, and re-inserting schema_version
  // rows would corrupt version tracking.
  it('should skip already-applied migrations', () => {
    const dbPath = join(tempDir, 'reopen.db');
    const db1 = getDatabaseAt(dbPath);
    const versionsBefore = db1.prepare('SELECT version FROM schema_version ORDER BY version').all();
    db1.close();

    // Re-open — no new migrations should run
    const db2 = getDatabaseAt(dbPath);
    const versionsAfter = db2.prepare('SELECT version FROM schema_version ORDER BY version').all();
    expect(versionsAfter).toEqual(versionsBefore);
    db2.close();
  });

  // WHY: If a user downgrades the CLI binary but keeps the DB, running
  // old migrations against a newer schema could corrupt data. The error
  // message must include both versions so the user knows what to upgrade.
  it('should detect downgrade and throw clear error', () => {
    const dbPath = join(tempDir, 'downgrade.db');

    // Create a database and manually insert a future schema version
    const rawDb = new Database(dbPath);
    rawDb.pragma('journal_mode = WAL');
    rawDb.exec(`CREATE TABLE IF NOT EXISTS schema_version (
      version INTEGER PRIMARY KEY,
      migrated_at TEXT NOT NULL
    )`);
    rawDb.prepare('INSERT INTO schema_version (version, migrated_at) VALUES (?, ?)').run(
      999, new Date().toISOString()
    );
    rawDb.close();

    expect(() => getDatabaseAt(dbPath)).toThrow(
      `This database was created by a newer version of outlook-cli (schema v999). ` +
      `This binary supports up to schema v${CURRENT_SCHEMA_VERSION}. Please upgrade.`
    );
  });

  // WHY: Idempotency is the strongest migration guarantee — opening the
  // same DB file twice must produce byte-identical schema and version
  // state. This catches migrations that use INSERT instead of INSERT OR
  // IGNORE or lack IF NOT EXISTS guards.
  it('should be idempotent — running migrations twice produces same schema', () => {
    const dbPath = join(tempDir, 'idempotent.db');
    const db1 = getDatabaseAt(dbPath);

    const tables1 = db1.prepare("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name").all().map(r => r.name);
    const version1 = db1.prepare('SELECT MAX(version) as v FROM schema_version').get().v;
    db1.close();

    const db2 = getDatabaseAt(dbPath);
    const tables2 = db2.prepare("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name").all().map(r => r.name);
    const version2 = db2.prepare('SELECT MAX(version) as v FROM schema_version').get().v;
    db2.close();

    expect(tables2).toEqual(tables1);
    expect(version2).toBe(version1);
  });
});
