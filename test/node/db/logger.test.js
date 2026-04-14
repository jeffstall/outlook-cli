import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { getDatabaseAt } from '../../../src/node/db/database.js';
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

describe('database creation', () => {
  it('should create tables', () => {
    const tables = db.prepare(
      "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"
    ).all().map(r => r.name);
    expect(tables).toContain('operations');
    expect(tables).toContain('delta_state');
    expect(tables).toContain('cache_metadata');
    expect(tables).toContain('schema_version');
  });

  it('should enable WAL mode', () => {
    const mode = db.pragma('journal_mode', { simple: true });
    expect(mode).toBe('wal');
  });

  it('should track schema version', () => {
    const version = db.prepare('SELECT MAX(version) as v FROM schema_version').get();
    expect(version.v).toBe(1);
  });

  it('should be idempotent on re-run', () => {
    // Opening a second DB at the same path should not fail
    const db2 = getDatabaseAt(join(tempDir, 'test.db'));
    const version = db2.prepare('SELECT MAX(version) as v FROM schema_version').get();
    expect(version.v).toBe(1);
    db2.close();
  });
});

describe('startOperation', () => {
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

  it('should store request summary as JSON', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', { top: 25 }, null, db);
    const op = getOperation(id, db);
    expect(JSON.parse(op.request_summary)).toEqual({ top: 25 });
  });

  it('should link parent operation', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const childId = startOperation('work@example.com', 'delta sync', 'GET /me/messages/delta', null, parentId, db);
    const child = getOperation(childId, db);
    expect(child.parent_id).toBe(parentId);
  });
});

describe('completeOperation', () => {
  it('should update status and set completed_at and duration_ms', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    completeOperation(id, { count: 10 }, db);

    const op = getOperation(id, db);
    expect(op.status).toBe('completed');
    expect(op.completed_at).toBeTruthy();
    expect(op.duration_ms).toBeGreaterThanOrEqual(0);
    expect(JSON.parse(op.response_summary)).toEqual({ count: 10 });
  });

  it('should work without response summary', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    completeOperation(id, null, db);
    const op = getOperation(id, db);
    expect(op.status).toBe('completed');
    expect(op.response_summary).toBeNull();
  });
});

describe('failOperation', () => {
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

  it('should handle string errors', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    failOperation(id, 'something went wrong', db);
    const op = getOperation(id, db);
    expect(op.error_message).toBe('something went wrong');
    expect(op.error_stack).toBeNull();
  });
});

describe('listOperations', () => {
  beforeEach(() => {
    startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    startOperation('work@example.com', 'mail send', 'POST /me/sendMail', null, null, db);
    startOperation('personal@example.com', 'cal list', 'GET /me/events', null, null, db);
  });

  it('should return all operations', () => {
    const ops = listOperations({}, db);
    expect(ops).toHaveLength(3);
  });

  it('should filter by account', () => {
    const ops = listOperations({ account: 'work@example.com' }, db);
    expect(ops).toHaveLength(2);
  });

  it('should filter by command', () => {
    const ops = listOperations({ command: 'mail' }, db);
    expect(ops).toHaveLength(2);
  });

  it('should filter by status', () => {
    const id = startOperation('work@example.com', 'test', 'test', null, null, db);
    completeOperation(id, null, db);
    const ops = listOperations({ status: 'completed' }, db);
    expect(ops).toHaveLength(1);
  });

  it('should respect top limit', () => {
    const ops = listOperations({ top: 2 }, db);
    expect(ops).toHaveLength(2);
  });
});

describe('getChildOperations', () => {
  it('should return children ordered by started_at', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const child1 = startOperation('work@example.com', 'delta', 'delta sync 1', null, parentId, db);
    const child2 = startOperation('work@example.com', 'delta', 'delta sync 2', null, parentId, db);

    const children = getChildOperations(parentId, db);
    expect(children).toHaveLength(2);
    expect(children[0].id).toBe(child1);
    expect(children[1].id).toBe(child2);
  });

  it('should return empty array when no children', () => {
    const parentId = startOperation('work@example.com', 'watch', 'watch inbox', null, null, db);
    const children = getChildOperations(parentId, db);
    expect(children).toHaveLength(0);
  });
});

describe('searchOperations', () => {
  it('should find matches in command', () => {
    startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const results = searchOperations('inbox', 50, db);
    expect(results).toHaveLength(1);
  });

  it('should find matches in operation', () => {
    startOperation('work@example.com', 'test', 'GET /me/messages', null, null, db);
    const results = searchOperations('messages', 50, db);
    expect(results).toHaveLength(1);
  });

  it('should find matches in error_message', () => {
    const id = startOperation('work@example.com', 'test', 'test op', null, null, db);
    failOperation(id, new Error('timeout occurred'), db);
    const results = searchOperations('timeout', 50, db);
    expect(results).toHaveLength(1);
  });

  it('should find matches in request_summary', () => {
    startOperation('work@example.com', 'test', 'test op', { folder: 'Drafts' }, null, db);
    const results = searchOperations('Drafts', 50, db);
    expect(results).toHaveLength(1);
  });
});

describe('compactOperations', () => {
  it('should delete old entries and return count', () => {
    startOperation('work@example.com', 'old', 'old op', null, null, db);
    startOperation('work@example.com', 'new', 'new op', null, null, db);

    // Delete everything before far future — should remove all
    const deleted = compactOperations('2099-01-01', db);
    expect(deleted).toBe(2);

    const remaining = listOperations({}, db);
    expect(remaining).toHaveLength(0);
  });

  it('should not delete entries after the cutoff date', () => {
    startOperation('work@example.com', 'recent', 'recent op', null, null, db);

    // Delete everything before 2000 — should remove nothing
    const deleted = compactOperations('2000-01-01', db);
    expect(deleted).toBe(0);

    const remaining = listOperations({}, db);
    expect(remaining).toHaveLength(1);
  });
});

describe('getStats', () => {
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
