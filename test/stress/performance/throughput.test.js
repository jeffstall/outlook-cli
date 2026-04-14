/**
 * @perf Performance benchmarks for core operations.
 *
 * Measures throughput for the most performance-sensitive operations:
 * message formatting, SQLite operations, and permission resolution.
 *
 * Coverage:
 * - Text formatting: 1K messages in < 500ms
 * - JSON serialization: 1K messages in < 200ms
 * - Markdown formatting: 1K messages in < 1s
 * - SQLite insert: 1K rows in < 1s (with WAL mode)
 * - SQLite query: latest 100 from 10K rows in < 100ms (indexed)
 * - Permission resolution: 1K iterations in < 500ms
 *
 * These benchmarks use generous thresholds to avoid flaky CI failures
 * while still catching order-of-magnitude regressions.
 *
 * Related: src/node/output/formatter.js (text formatting)
 *          src/node/output/markdown.js (markdown formatting)
 *          src/node/security/permissions.js (permission resolution)
 */
import { describe, it, expect } from 'vitest';
import { generateMessages } from '../fixtures/generate-mail.js';
import * as textFormatter from '../../../src/node/output/formatter.js';
import * as markdownFormatter from '../../../src/node/output/markdown.js';
import * as htmlFormatter from '../../../src/node/output/html.js';
import Database from 'better-sqlite3';
import { tmpdir } from 'os';
import { join } from 'path';
import { mkdtempSync, rmSync } from 'fs';
import { resolvePermissions } from '../../../src/node/security/permissions.js';

const SKIP = !!process.env.SKIP_STRESS;

describe.skipIf(SKIP)('throughput: message formatting', () => {
  const messages = generateMessages(1000);

  it('should format 1K messages as text in under 500ms', () => {
    const start = performance.now();
    const output = textFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(elapsed).toBeLessThan(500);
  });

  it('should format 1K messages as JSON in under 200ms', () => {
    const start = performance.now();
    const output = JSON.stringify(messages, null, 2);
    const elapsed = performance.now() - start;

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(elapsed).toBeLessThan(200);
  });

  it('should format 1K messages as markdown in under 1s', () => {
    const start = performance.now();
    const output = markdownFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(elapsed).toBeLessThan(1000);
  });
});

describe.skipIf(SKIP)('throughput: SQLite operations', () => {
  let tempDir;
  let db;

  it('should insert 1K rows in under 1s', () => {
    tempDir = mkdtempSync(join(tmpdir(), 'perf-'));
    db = new Database(join(tempDir, 'perf.db'));
    try {
      db.exec(`
        CREATE TABLE messages (
          id TEXT PRIMARY KEY,
          subject TEXT,
          sender TEXT,
          received TEXT,
          is_read INTEGER
        )
      `);

      const stmt = db.prepare(
        'INSERT INTO messages (id, subject, sender, received, is_read) VALUES (?, ?, ?, ?, ?)'
      );

      const start = performance.now();
      const tx = db.transaction(() => {
        for (let i = 0; i < 1000; i++) {
          stmt.run(`msg-${i}`, `Subject ${i}`, `sender${i}@test.com`, new Date().toISOString(), i % 2);
        }
      });
      tx();
      const elapsed = performance.now() - start;

      expect(db.prepare('SELECT COUNT(*) AS c FROM messages').get().c).toBe(1000);
      expect(elapsed).toBeLessThan(1000);
    } finally {
      db.close();
      rmSync(tempDir, { recursive: true, force: true });
    }
  });

  it('should query latest 100 from 10K rows in under 100ms', () => {
    tempDir = mkdtempSync(join(tmpdir(), 'perf-'));
    db = new Database(join(tempDir, 'perf.db'));
    try {
      db.exec(`
        CREATE TABLE messages (
          id TEXT PRIMARY KEY,
          subject TEXT,
          sender TEXT,
          received TEXT,
          is_read INTEGER
        );
        CREATE INDEX idx_received ON messages(received);
      `);

      const stmt = db.prepare(
        'INSERT INTO messages (id, subject, sender, received, is_read) VALUES (?, ?, ?, ?, ?)'
      );
      const tx = db.transaction(() => {
        for (let i = 0; i < 10000; i++) {
          stmt.run(`msg-${i}`, `Subject ${i}`, `sender${i}@test.com`, new Date(Date.now() - i * 1000).toISOString(), i % 2);
        }
      });
      tx();

      const start = performance.now();
      const rows = db.prepare('SELECT * FROM messages ORDER BY received DESC LIMIT 100').all();
      const elapsed = performance.now() - start;

      expect(rows).toHaveLength(100);
      expect(elapsed).toBeLessThan(100);
    } finally {
      db.close();
      rmSync(tempDir, { recursive: true, force: true });
    }
  });
});

describe.skipIf(SKIP)('throughput: permission resolution', () => {
  it('should resolve permissions 1K times in under 500ms', () => {
    const accountsData = {
      defaults: {
        permissions: ['Mail.Read', 'Calendars.Read'],
        send: false,
      },
      accounts: {
        work: {
          client_id: 'test-id',
          tenant_id: 'test-tenant',
          permissions: ['+Mail.ReadWrite'],
        },
      },
    };

    const start = performance.now();
    for (let i = 0; i < 1000; i++) {
      resolvePermissions('work', accountsData);
    }
    const elapsed = performance.now() - start;

    expect(elapsed).toBeLessThan(500);
  });
});
