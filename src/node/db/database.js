/**
 * SQLite database manager for outlook-cli.
 *
 * Uses better-sqlite3 for synchronous, WAL-mode access to the shared
 * database at ~/.outlook-cli/outlook-cli.db.
 *
 * WAL mode is critical — it allows concurrent readers (multiple CLI processes)
 * while one writer holds the database. Without WAL, concurrent instances
 * would see SQLITE_BUSY errors.
 */
import Database from 'better-sqlite3';
import { join } from 'path';
import { homedir } from 'os';
import { mkdirSync, existsSync } from 'fs';

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const DB_PATH = join(CONFIG_DIR, 'outlook-cli.db');

let _db = null;

const migrations = [

  // Version 1: Operations log + delta state + cache metadata
  (db) => {
    db.exec(`
      CREATE TABLE operations (
        id TEXT PRIMARY KEY,
        parent_id TEXT,
        account TEXT NOT NULL,
        command TEXT NOT NULL,
        operation TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'started',
        started_at TEXT NOT NULL,
        completed_at TEXT,
        duration_ms INTEGER,
        request_summary TEXT,
        response_summary TEXT,
        error_message TEXT,
        error_stack TEXT,
        metadata TEXT,
        FOREIGN KEY (parent_id) REFERENCES operations(id)
      );

      CREATE TABLE delta_state (
        account TEXT NOT NULL,
        resource TEXT NOT NULL,
        folder TEXT,
        delta_token TEXT,
        last_sync_at TEXT,
        PRIMARY KEY (account, resource, folder)
      );

      CREATE TABLE cache_metadata (
        account TEXT PRIMARY KEY,
        last_refresh_at TEXT,
        token_expiry_at TEXT,
        scopes TEXT
      );

      CREATE INDEX idx_operations_account ON operations(account);
      CREATE INDEX idx_operations_started ON operations(started_at);
      CREATE INDEX idx_operations_command ON operations(command);
      CREATE INDEX idx_operations_status ON operations(status);
      CREATE INDEX idx_operations_parent ON operations(parent_id);
    `);
  },

  // Version 2: Add correlation_id to operations
  (db) => {
    db.exec(`ALTER TABLE operations ADD COLUMN correlation_id TEXT`);
    db.exec(`CREATE INDEX idx_operations_correlation ON operations(correlation_id)`);
  },

  // Version 3: Add user, runtime, version columns for structured logging
  (db) => {
    db.exec(`ALTER TABLE operations ADD COLUMN user TEXT`);
    db.exec(`ALTER TABLE operations ADD COLUMN runtime TEXT`);
    db.exec(`ALTER TABLE operations ADD COLUMN version TEXT`);
  },
];

export const CURRENT_SCHEMA_VERSION = migrations.length;

export function getDatabase() {
  if (_db) return _db;

  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true });
  }

  _db = new Database(DB_PATH);
  _db.pragma('journal_mode = WAL');
  _db.pragma('busy_timeout = 5000');

  runMigrations(_db);
  return _db;
}

function runMigrations(db) {
  db.exec(`CREATE TABLE IF NOT EXISTS schema_version (
    version INTEGER PRIMARY KEY,
    migrated_at TEXT NOT NULL
  )`);

  const currentVersion = db.prepare('SELECT MAX(version) as v FROM schema_version').get()?.v || 0;

  if (currentVersion > CURRENT_SCHEMA_VERSION) {
    throw new Error(
      `This database was created by a newer version of outlook-cli (schema v${currentVersion}). ` +
      `This binary supports up to schema v${CURRENT_SCHEMA_VERSION}. Please upgrade.`
    );
  }

  for (let i = currentVersion; i < migrations.length; i++) {
    db.transaction(() => {
      migrations[i](db);
      db.prepare('INSERT INTO schema_version (version, migrated_at) VALUES (?, ?)').run(
        i + 1,
        new Date().toISOString()
      );
    })();
  }
}

export function closeDatabase() {
  if (_db) {
    _db.close();
    _db = null;
  }
}

// For tests: allow overriding the DB path
export function getDatabaseAt(path) {
  const db = new Database(path);
  db.pragma('journal_mode = WAL');
  db.pragma('busy_timeout = 5000');
  try {
    runMigrations(db);
  } catch (err) {
    db.close();
    throw err;
  }
  return db;
}
