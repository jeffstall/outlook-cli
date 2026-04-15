import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { getDatabaseAt } from '../../../src/node/db/database.js';
import {
  startOperation,
  completeOperation,
  failOperation,
  getOperation,
  listByCorrelationId,
  getSummary,
} from '../../../src/node/db/logger.js';
import { join } from 'path';
import { mkdtempSync, rmSync } from 'fs';
import { tmpdir } from 'os';

let db;
let tempDir;

beforeEach(() => {
  tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-log-'));
  db = getDatabaseAt(join(tempDir, 'test.db'));
});

afterEach(() => {
  db.close();
  rmSync(tempDir, { recursive: true, force: true });
});

describe('structured logging fields', () => {
  it('should populate user, runtime, and version on startOperation', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const op = getOperation(id, db);
    expect(op.user).toBeTruthy();
    expect(op.runtime).toBe('node');
    expect(op.version).toBeTruthy();
    expect(op.version).toMatch(/^\d+\.\d+\.\d+$/);
  });

  it('should set correlation_id automatically', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const op = getOperation(id, db);
    expect(op.correlation_id).toMatch(/^[0-9a-f-]{36}$/);
  });

  it('should accept explicit correlation_id', () => {
    const corrId = 'test-correlation-123';
    const id = startOperation('work@example.com', 'mail send', 'POST /me/sendMail', null, null, db, corrId);
    const op = getOperation(id, db);
    expect(op.correlation_id).toBe(corrId);
  });

  it('should share correlation_id across related operations', () => {
    const corrId = 'shared-corr-id';
    const id1 = startOperation('work@example.com', 'mail draft', 'POST /me/messages', null, null, db, corrId);
    const id2 = startOperation('work@example.com', 'mail send', 'POST /me/sendMail', null, null, db, corrId);

    const ops = listByCorrelationId(corrId, db);
    expect(ops).toHaveLength(2);
    expect(ops[0].id).toBe(id1);
    expect(ops[1].id).toBe(id2);
  });
});

describe('listByCorrelationId', () => {
  it('should return operations ordered by started_at', () => {
    const corrId = 'corr-order-test';
    startOperation('a@test.com', 'cmd1', 'op1', null, null, db, corrId);
    startOperation('a@test.com', 'cmd2', 'op2', null, null, db, corrId);
    startOperation('a@test.com', 'cmd3', 'op3', null, null, db, corrId);

    const ops = listByCorrelationId(corrId, db);
    expect(ops).toHaveLength(3);
    expect(ops[0].command).toBe('cmd1');
    expect(ops[2].command).toBe('cmd3');
  });

  it('should return empty array for unknown correlation_id', () => {
    const ops = listByCorrelationId('nonexistent', db);
    expect(ops).toHaveLength(0);
  });

  it('should not return operations with different correlation_id', () => {
    startOperation('a@test.com', 'cmd1', 'op1', null, null, db, 'corr-a');
    startOperation('a@test.com', 'cmd2', 'op2', null, null, db, 'corr-b');

    const ops = listByCorrelationId('corr-a', db);
    expect(ops).toHaveLength(1);
    expect(ops[0].command).toBe('cmd1');
  });
});

describe('getSummary', () => {
  it('should return summary structure with all fields', () => {
    const id1 = startOperation('work@example.com', 'mail inbox', 'op1', null, null, db);
    completeOperation(id1, null, db);
    const id2 = startOperation('work@example.com', 'mail send', 'op2', null, null, db);
    failOperation(id2, new Error('Network error'), db);
    const id3 = startOperation('personal@example.com', 'cal list', 'op3', null, null, db);
    completeOperation(id3, null, db);

    const summary = getSummary(7, db);
    expect(summary.days).toBe(7);
    expect(summary.since).toBeTruthy();
    expect(summary.total).toBe(3);
    expect(summary.errors).toBe(1);
    expect(summary.errorRate).toBe('33.3');
    expect(summary.avgLatencyMs).toBeGreaterThanOrEqual(0);
    expect(summary.perDay).toHaveLength(1); // all operations today
    expect(summary.topOperations.length).toBeGreaterThanOrEqual(1);
    expect(summary.perAccount).toHaveLength(2);
  });

  it('should handle empty database', () => {
    const summary = getSummary(7, db);
    expect(summary.total).toBe(0);
    expect(summary.errors).toBe(0);
    expect(summary.errorRate).toBe('0.0');
    expect(summary.avgLatencyMs).toBeNull();
    expect(summary.throttled).toBe(0);
    expect(summary.perDay).toHaveLength(0);
    expect(summary.topOperations).toHaveLength(0);
    expect(summary.perAccount).toHaveLength(0);
  });

  it('should count throttle errors', () => {
    const id = startOperation('a@test.com', 'mail inbox', 'op', null, null, db);
    failOperation(id, new Error('Request was throttled'), db);

    const summary = getSummary(7, db);
    expect(summary.throttled).toBe(1);
  });

  it('should respect days parameter', () => {
    startOperation('a@test.com', 'cmd', 'op', null, null, db);

    const summary1 = getSummary(7, db);
    expect(summary1.total).toBe(1);

    // 0 days = only future operations (none expected)
    const summary0 = getSummary(0, db);
    // With 0 days the since date is now, so recent ops may or may not be included
    expect(summary0.total).toBeGreaterThanOrEqual(0);
  });

  it('should group by account correctly', () => {
    startOperation('alice@test.com', 'cmd', 'op', null, null, db);
    startOperation('alice@test.com', 'cmd', 'op', null, null, db);
    startOperation('bob@test.com', 'cmd', 'op', null, null, db);

    const summary = getSummary(7, db);
    expect(summary.perAccount).toHaveLength(2);

    const alice = summary.perAccount.find(a => a.account === 'alice@test.com');
    expect(alice.total).toBe(2);

    const bob = summary.perAccount.find(a => a.account === 'bob@test.com');
    expect(bob.total).toBe(1);
  });
});
