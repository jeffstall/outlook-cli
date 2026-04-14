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

  it('should handle bulk delete and verify emptiness', () => {
    db.exec("DELETE FROM stress_operations WHERE status = 'updated'");

    const count = db.prepare('SELECT COUNT(*) as c FROM stress_operations').get();
    expect(count.c).toBe(0);
  });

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
