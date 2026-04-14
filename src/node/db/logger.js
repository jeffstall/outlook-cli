/**
 * Operation logger with correlation IDs.
 *
 * Every CLI command and Graph API call gets a unique correlation ID.
 * Operations can be nested (parent_id) for tracing:
 *   "watch" → "delta sync" → "list messages" → "GET /me/messages"
 *
 * Usage:
 *   const opId = startOperation('work', 'mail inbox', 'GET /me/messages', { top: 25 });
 *   try {
 *     const result = await doWork();
 *     completeOperation(opId, { count: result.length });
 *   } catch (err) {
 *     failOperation(opId, err);
 *   }
 */
import { randomUUID } from 'crypto';
import { getDatabase } from './database.js';

export function startOperation(account, command, operation, requestSummary = null, parentId = null, db = null) {
  const id = randomUUID();
  db = db || getDatabase();
  db.prepare(`
    INSERT INTO operations (id, parent_id, account, command, operation, status, started_at, request_summary)
    VALUES (?, ?, ?, ?, ?, 'started', datetime('now'), ?)
  `).run(id, parentId, account, command, operation, requestSummary ? JSON.stringify(requestSummary) : null);
  return id;
}

export function completeOperation(id, responseSummary = null, db = null) {
  db = db || getDatabase();
  db.prepare(`
    UPDATE operations 
    SET status = 'completed',
        completed_at = datetime('now'),
        duration_ms = CAST((julianday('now') - julianday(started_at)) * 86400000 AS INTEGER),
        response_summary = ?
    WHERE id = ?
  `).run(responseSummary ? JSON.stringify(responseSummary) : null, id);
}

export function failOperation(id, error, db = null) {
  db = db || getDatabase();
  const errMsg = error instanceof Error ? error.message : String(error);
  const errStack = error instanceof Error ? error.stack : null;
  db.prepare(`
    UPDATE operations
    SET status = 'failed',
        completed_at = datetime('now'),
        duration_ms = CAST((julianday('now') - julianday(started_at)) * 86400000 AS INTEGER),
        error_message = ?,
        error_stack = ?
    WHERE id = ?
  `).run(errMsg, errStack, id);
}

export function getOperation(id, db = null) {
  db = db || getDatabase();
  return db.prepare('SELECT * FROM operations WHERE id = ?').get(id);
}

export function listOperations({ account, command, status, since, top = 50 } = {}, db = null) {
  db = db || getDatabase();
  let sql = 'SELECT * FROM operations WHERE 1=1';
  const params = [];

  if (account) { sql += ' AND account = ?'; params.push(account); }
  if (command) { sql += ' AND command LIKE ?'; params.push(`%${command}%`); }
  if (status) { sql += ' AND status = ?'; params.push(status); }
  if (since) { sql += ' AND started_at >= ?'; params.push(since); }

  sql += ' ORDER BY started_at DESC LIMIT ?';
  params.push(top);

  return db.prepare(sql).all(...params);
}

export function getChildOperations(parentId, db = null) {
  db = db || getDatabase();
  return db.prepare('SELECT * FROM operations WHERE parent_id = ? ORDER BY started_at').all(parentId);
}

export function searchOperations(query, top = 50, db = null) {
  db = db || getDatabase();
  return db.prepare(`
    SELECT * FROM operations 
    WHERE command LIKE ? OR operation LIKE ? OR error_message LIKE ? OR request_summary LIKE ?
    ORDER BY started_at DESC LIMIT ?
  `).all(`%${query}%`, `%${query}%`, `%${query}%`, `%${query}%`, top);
}

export function compactOperations(beforeDate, db = null) {
  db = db || getDatabase();
  const result = db.prepare('DELETE FROM operations WHERE started_at < ?').run(beforeDate);
  return result.changes;
}

export function getStats(db = null) {
  db = db || getDatabase();
  return {
    total: db.prepare('SELECT COUNT(*) as count FROM operations').get().count,
    completed: db.prepare("SELECT COUNT(*) as count FROM operations WHERE status = 'completed'").get().count,
    failed: db.prepare("SELECT COUNT(*) as count FROM operations WHERE status = 'failed'").get().count,
    avgDurationMs: db.prepare("SELECT AVG(duration_ms) as avg FROM operations WHERE duration_ms IS NOT NULL").get().avg,
    byCommand: db.prepare("SELECT command, COUNT(*) as count FROM operations GROUP BY command ORDER BY count DESC LIMIT 10").all(),
    byAccount: db.prepare("SELECT account, COUNT(*) as count FROM operations GROUP BY account ORDER BY count DESC").all(),
  };
}
