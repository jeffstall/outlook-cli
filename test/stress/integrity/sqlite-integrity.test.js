/**
 * @stress Integrity test: SQLite database operations under load.
 *
 * Tests better-sqlite3 behavior under stress conditions that mirror
 * production usage (rapid writes, bulk operations, WAL mode).
 *
 * Coverage:
 * - 10K sequential inserts in a single transaction (< 5s)
 * - Row verification after bulk insert (spot-check data integrity)
 * - Rapid UPDATE across all 10K rows
 * - Bulk DELETE and emptiness verification
 * - Concurrent-like interleaved read-write cycles (1K iterations)
 * - WAL compaction: write → delete → checkpoint → verify survivors
 *
 * Uses a test-specific database file (cleaned up in afterAll) to avoid
 * interfering with production data.
 *
 * Related: src/node/db/ (database layer)
 *          src/node/telemetry/collector.js (SQLite persistence)
 */

import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import Database from 'better-sqlite3';
import { join } from 'path';
import { unlinkSync } from 'fs';

const SKIP = !!process.env.SKIP_STRESS;

// Use a test-specific database file in the project directory
const TEST_DB_PATH = join(import.meta.dirname, '..', '..', '..', 'test-stress-sqlite.db');

// ── RAPID WRITES ────────────────────────────────────────────────────
// Validates that better-sqlite3 handles high-throughput write patterns
// matching the production operation logger (batched inserts, bulk
// updates, bulk deletes, interleaved read-write).

describe.skipIf(SKIP)('sqlite-integrity: rapid writes', () => {
  let db;

  beforeAll(() => {
    db = new Database(TEST_DB_PATH);
    db.pragma('journal_mode = WAL');
    db.pragma('busy_timeout = 5000');

    db.exec(`
      CREATE TABLE IF NOT EXISTS stress_operations (
        id TEXT PRIMARY KEY,
        account TEXT NOT NULL,
        command TEXT NOT NULL,
        status TEXT NOT NULL,
        created_at TEXT NOT NULL,
        data TEXT
      )
    `);
  });

  afterAll(() => {
    if (db) {
      db.exec('DROP TABLE IF EXISTS stress_operations');
      db.close();
    }
    try { unlinkSync(TEST_DB_PATH); } catch { /* ignore */ }
    try { unlinkSync(TEST_DB_PATH + '-wal'); } catch { /* ignore */ }
    try { unlinkSync(TEST_DB_PATH + '-shm'); } catch { /* ignore */ }
  });

  // WHY: The production operation logger (src/node/db/logger.js) batches
  // writes inside a single transaction. This verifies that 10K inserts
  // in one transaction complete under 5s — a regression here means WAL
  // contention or fsync overhead is unacceptable for real workloads.
  // IF THIS FAILS: Check disk I/O, WAL pragma, or transaction boundaries.
  it('should handle 10K sequential inserts', () => {
    const insert = db.prepare(
      'INSERT OR REPLACE INTO stress_operations (id, account, command, status, created_at, data) VALUES (?, ?, ?, ?, ?, ?)'
    );

    const start = performance.now();
    const tx = db.transaction(() => {
      for (let i = 0; i < 10_000; i++) {
        insert.run(
          `op-${i}`,
          'test-account',
          'mail list',
          'completed',
          new Date().toISOString(),
          JSON.stringify({ index: i, payload: `data-${i}` })
        );
      }
    });
    tx();
    const elapsed = performance.now() - start;

    // 10K inserts in a transaction should be fast (< 5 seconds)
    expect(elapsed).toBeLessThan(5000);

    // Verify all rows persisted
    const count = db.prepare('SELECT COUNT(*) as c FROM stress_operations').get();
    expect(count.c).toBe(10_000);
  });

  // WHY: Confirms that none of the 10K rows were silently corrupted or
  // lost during the bulk insert. Spot-checks specific rows to catch
  // data shuffling bugs (e.g., wrong payload bound to wrong id).
  // IF THIS FAILS: The INSERT binding order may have shifted, or WAL
  // replay dropped rows.
  it('should verify all 10K rows are correct', () => {
    const rows = db.prepare('SELECT * FROM stress_operations ORDER BY id').all();
    expect(rows).toHaveLength(10_000);

    // Spot-check a few rows
    const row0 = rows.find(r => r.id === 'op-0');
    expect(row0.account).toBe('test-account');
    expect(row0.status).toBe('completed');
    expect(JSON.parse(row0.data).index).toBe(0);

    const row999 = rows.find(r => r.id === 'op-999');
    expect(row999).toBeDefined();
    expect(JSON.parse(row999.data).index).toBe(999);
  });

  // WHY: The operation logger updates status fields (start → complete →
  // fail) on every tracked command. This ensures 10K UPDATEs in a single
  // transaction don't corrupt existing rows or silently skip any.
  // IF THIS FAILS: Check for row-locking issues or partial transaction
  // rollback under WAL mode.
  it('should handle rapid updates across all rows', () => {
    const update = db.prepare(
      'UPDATE stress_operations SET status = ?, data = ? WHERE id = ?'
    );

    const tx = db.transaction(() => {
      for (let i = 0; i < 10_000; i++) {
        update.run('updated', JSON.stringify({ index: i, updated: true }), `op-${i}`);
      }
    });
    tx();

    // Verify all updated
    const updated = db.prepare(
      "SELECT COUNT(*) as c FROM stress_operations WHERE status = 'updated'"
    ).get();
    expect(updated.c).toBe(10_000);
  });

  // WHY: Telemetry and operation logs are periodically pruned. A bulk
  // DELETE that leaves behind phantom rows would cause stale data to
  // accumulate and inflate the database file indefinitely.
  // IF THIS FAILS: The DELETE WHERE clause may not match the updated
  // status, or a trigger/constraint is preventing deletion.
  it('should handle bulk delete and verify emptiness', () => {
    db.exec("DELETE FROM stress_operations WHERE status = 'updated'");

    const count = db.prepare('SELECT COUNT(*) as c FROM stress_operations').get();
    expect(count.c).toBe(0);
  });

  // WHY: Simulates the production pattern where the watcher writes delta
  // results while a CLI read command queries the same table. Each of the
  // 1K iterations writes then immediately reads back, ensuring WAL mode
  // provides read-after-write consistency without explicit locking.
  // IF THIS FAILS: WAL readers may be seeing stale snapshots, or
  // busy_timeout is too short for the write throughput.
  it('should handle concurrent-like rapid read-write cycles', () => {
    const insert = db.prepare(
      'INSERT INTO stress_operations (id, account, command, status, created_at, data) VALUES (?, ?, ?, ?, ?, ?)'
    );
    const select = db.prepare('SELECT * FROM stress_operations WHERE id = ?');

    // Simulate rapid interleaved read-write
    for (let i = 0; i < 1000; i++) {
      insert.run(`rw-${i}`, 'test', 'cmd', 'ok', new Date().toISOString(), `data-${i}`);
      const row = select.get(`rw-${i}`);
      expect(row).toBeDefined();
      expect(row.data).toBe(`data-${i}`);
    }

    const count = db.prepare('SELECT COUNT(*) as c FROM stress_operations').get();
    expect(count.c).toBe(1000);
  });
});

// ── WAL COMPACTION ──────────────────────────────────────────────────
// Validates that WAL checkpoint (TRUNCATE) correctly merges the
// write-ahead log back into the main database without losing data.
// Production relies on WAL mode for concurrent access in the operation
// logger; a broken checkpoint could silently drop committed rows.

describe.skipIf(SKIP)('sqlite-integrity: WAL compaction', () => {
  let db;

  beforeAll(() => {
    db = new Database(TEST_DB_PATH);
    db.pragma('journal_mode = WAL');
    db.pragma('busy_timeout = 5000');

    db.exec(`
      CREATE TABLE IF NOT EXISTS compact_test (
        id INTEGER PRIMARY KEY,
        value TEXT
      )
    `);
  });

  afterAll(() => {
    if (db) {
      db.exec('DROP TABLE IF EXISTS compact_test');
      db.close();
    }
    try { unlinkSync(TEST_DB_PATH); } catch { /* ignore */ }
    try { unlinkSync(TEST_DB_PATH + '-wal'); } catch { /* ignore */ }
    try { unlinkSync(TEST_DB_PATH + '-shm'); } catch { /* ignore */ }
  });

  // WHY: Exercises the full WAL lifecycle: bulk insert → selective
  // delete → TRUNCATE checkpoint → verify survivors. This catches
  // regressions where checkpoint loses rows that should have survived
  // the delete, or where deleted rows reappear after WAL replay.
  // IF THIS FAILS: The WAL checkpoint may be incomplete, or the DELETE
  // predicate (id % 2) is not evaluating correctly after replay.
  it('should write, delete, checkpoint, and verify remaining data', () => {
    // Insert 5000 rows
    const insert = db.prepare('INSERT INTO compact_test (id, value) VALUES (?, ?)');
    const tx = db.transaction(() => {
      for (let i = 0; i < 5000; i++) {
        insert.run(i, `value-${i}`);
      }
    });
    tx();

    // Delete even rows
    db.exec('DELETE FROM compact_test WHERE id % 2 = 0');

    // Force WAL checkpoint
    db.pragma('wal_checkpoint(TRUNCATE)');

    // Verify remaining data
    const count = db.prepare('SELECT COUNT(*) as c FROM compact_test').get();
    expect(count.c).toBe(2500);

    // Verify only odd IDs remain
    const rows = db.prepare('SELECT id FROM compact_test ORDER BY id LIMIT 5').all();
    expect(rows.map(r => r.id)).toEqual([1, 3, 5, 7, 9]);
  });
});
