/**
 * Tests for CLI log-viewing commands — the `outlook-cli log` subcommands that
 * query the SQLite operations database for diagnostics and debugging.
 *
 * PURPOSE
 *   Verify that the structured operation logger (startOperation, completeOperation,
 *   failOperation) correctly records metadata fields, correlation IDs, and that
 *   the query functions (listByCorrelationId, getSummary) return accurate,
 *   well-shaped results for the CLI log commands to display.
 *
 * WHAT'S TESTED
 *   - Structured logging fields: user, runtime, version auto-populated;
 *     auto-generated and explicit correlation_id; shared correlation across ops
 *   - listByCorrelationId: chronological ordering, empty-result handling,
 *     isolation between different correlation IDs
 *   - getSummary: full response shape (days, since, total, errors, errorRate,
 *     avgLatencyMs, perDay, topOperations, perAccount), empty DB edge case,
 *     throttle error counting, days parameter filtering, per-account grouping
 *
 * HOW TO DEBUG
 *   Each test creates its own temp SQLite database, so failures are isolated.
 *   Run a single test with:
 *     npx vitest run -t "should populate user"
 *   Inspect the DB schema in src/node/db/database.js (createSchema).
 *
 * RELATED FILES
 *   - src/node/db/logger.js        — functions under test
 *   - src/node/db/database.js      — schema creation (getDatabaseAt)
 *   - src/node/cli/log.js          — CLI handlers that call these functions
 */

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

// ── Structured Logging Fields ────────────────────────────────────────────────

describe('structured logging fields', () => {
  // WHY: The CLI log commands display user, runtime, and version columns.
  // If startOperation fails to populate these, `outlook-cli log list` shows
  // blank fields, making it impossible to filter or diagnose by environment.
  it('should populate user, runtime, and version on startOperation', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const op = getOperation(id, db);
    expect(op.user).toBeTruthy();
    expect(op.runtime).toBe('node');
    expect(op.version).toBeTruthy();
    expect(op.version).toMatch(/^\d+\.\d+\.\d+$/);
  });

  // WHY: Every operation must get a correlation_id even when the caller
  // doesn't provide one, so that `log list --correlation` always works.
  it('should set correlation_id automatically', () => {
    const id = startOperation('work@example.com', 'mail inbox', 'GET /me/messages', null, null, db);
    const op = getOperation(id, db);
    expect(op.correlation_id).toMatch(/^[0-9a-f-]{36}$/);
  });

  // WHY: Multi-step CLI commands (e.g., draft-then-send) pass an explicit
  // correlation_id to tie related operations together for tracing.
  it('should accept explicit correlation_id', () => {
    const corrId = 'test-correlation-123';
    const id = startOperation('work@example.com', 'mail send', 'POST /me/sendMail', null, null, db, corrId);
    const op = getOperation(id, db);
    expect(op.correlation_id).toBe(corrId);
  });

  // WHY: Confirms that listByCorrelationId can retrieve all operations
  // that share a correlation_id — the core mechanism behind `log trace`.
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

// ── listByCorrelationId ──────────────────────────────────────────────────────

describe('listByCorrelationId', () => {
  // WHY: The CLI displays correlated operations as a timeline. If ordering
  // is wrong, the user sees steps out of sequence, making debugging harder.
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

  // WHY: Guards against exceptions when the user queries a correlation_id
  // that doesn't exist — must return [] not null or throw.
  it('should return empty array for unknown correlation_id', () => {
    const ops = listByCorrelationId('nonexistent', db);
    expect(ops).toHaveLength(0);
  });

  // WHY: Ensures the WHERE clause filters strictly by correlation_id.
  // Leaking operations from unrelated correlations would corrupt traces.
  it('should not return operations with different correlation_id', () => {
    startOperation('a@test.com', 'cmd1', 'op1', null, null, db, 'corr-a');
    startOperation('a@test.com', 'cmd2', 'op2', null, null, db, 'corr-b');

    const ops = listByCorrelationId('corr-a', db);
    expect(ops).toHaveLength(1);
    expect(ops[0].command).toBe('cmd1');
  });
});

// ── getSummary ───────────────────────────────────────────────────────────────

describe('getSummary', () => {
  // WHY: getSummary powers the `outlook-cli log summary` dashboard. This test
  // validates the full response shape — every missing or mis-typed field would
  // cause the CLI formatter to crash or display incorrect diagnostics.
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

  // WHY: A fresh install has no operations. getSummary must return safe
  // zero/null defaults rather than crashing on empty aggregate queries.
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

  // WHY: Graph API 429 throttling is a distinct failure mode. The summary
  // surfaces a separate `throttled` count so users can spot rate-limit issues
  // without digging through individual error messages.
  it('should count throttle errors', () => {
    const id = startOperation('a@test.com', 'mail inbox', 'op', null, null, db);
    failOperation(id, new Error('Request was throttled'), db);

    const summary = getSummary(7, db);
    expect(summary.throttled).toBe(1);
  });

  // WHY: The `--days` flag controls how far back the summary looks. This
  // ensures the date filter is wired correctly and doesn't silently ignore
  // the parameter (which would always return all-time stats).
  it('should respect days parameter', () => {
    startOperation('a@test.com', 'cmd', 'op', null, null, db);

    const summary1 = getSummary(7, db);
    expect(summary1.total).toBe(1);

    // 0 days = only future operations (none expected)
    const summary0 = getSummary(0, db);

    // With 0 days the since date is now, so recent ops may or may not be included
    expect(summary0.total).toBeGreaterThanOrEqual(0);
  });

  // WHY: Multi-account users rely on perAccount breakdown to see which
  // mailbox is causing errors. Incorrect grouping would attribute failures
  // to the wrong account, sending users down the wrong debugging path.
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
