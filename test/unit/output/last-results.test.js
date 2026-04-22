/**
 * @file Tests for the local short-ID mapping (last-results.js).
 *
 * PURPOSE
 *   The last-results module is the UX glue that lets users type `mail read #1`
 *   instead of pasting 80-character base64 Graph IDs. After every list command
 *   the CLI writes a JSON file mapping 1-based indices to full Graph IDs;
 *   resolveId() then expands those short refs on subsequent commands.
 *   These tests verify both the write path (saveResultIds) and the read path
 *   (resolveId), including edge cases that would silently corrupt the mapping.
 *
 * WHAT IS TESTED
 *   - saveResultIds() persists a 1-based index → full Graph ID mapping to disk
 *   - resolveId() expands #N and bare N to the stored full ID
 *   - resolveId() passes through full Graph IDs and nullish values unchanged
 *   - Edge cases: empty arrays, null/undefined input, items missing `.id`,
 *     overwrite semantics, boundary at #999, and the 4-digit passthrough cutoff
 *
 * HOW TO DEBUG
 *   Each test uses vi.doMock('os') to redirect homedir to a unique temp folder,
 *   then re-imports last-results.js so the module-level config dir picks up the
 *   mock. If a test fails, inspect the JSON written to `tempDir/.outlook-cli/
 *   last-results.json` — the file is cleaned up in afterEach, so add a
 *   console.log(tempDir) before the failing assertion to capture its path.
 *
 * RELATED FILES
 *   - src/node/output/last-results.js  — the module under test
 *   - src/node/cli/mail.js             — consumes resolveId() for mail commands
 *   - src/node/cli/calendar.js         — consumes resolveId() for event commands
 */

import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { existsSync, readFileSync, writeFileSync, mkdirSync, rmSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';

// We need to intercept the config dir used by last-results.js.
// Since the module uses a const at module level, we mock fs to redirect.
let tempDir;

describe('last-results', () => {
  let saveResultIds, resolveId;

  beforeEach(async () => {
    tempDir = join(tmpdir(), `last-results-test-${Date.now()}-${Math.random().toString(36).slice(2)}`);
    mkdirSync(tempDir, { recursive: true });

    // Mock os.homedir so the module writes to our temp dir
    vi.doMock('os', async () => {
      const actual = await vi.importActual('os');
      return { ...actual, homedir: () => tempDir };
    });

    const mod = await import('../../../src/node/output/last-results.js');
    saveResultIds = mod.saveResultIds;
    resolveId = mod.resolveId;
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.resetModules();
    if (existsSync(tempDir)) {
      rmSync(tempDir, { recursive: true, force: true });
    }
  });

  // ── saveResultIds — write path ─────────────────────────────────────────
  describe('saveResultIds', () => {
    // WHY: Core happy-path — verifies that a normal list result produces the
    // expected JSON structure with 1-based keys and a count field, and that the
    // file is actually written to the correct config directory on disk.
    it('should save mapping for messages with id property', () => {
      const messages = [
        { id: 'AAMkAGI2abc', subject: 'Hello' },
        { id: 'AAMkAGI2def', subject: 'World' },
        { id: 'AAMkAGI2ghi', subject: 'Test' },
      ];

      saveResultIds(messages);

      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      expect(existsSync(file)).toBe(true);

      const data = JSON.parse(readFileSync(file, 'utf-8'));
      expect(data.ids['1']).toBe('AAMkAGI2abc');
      expect(data.ids['2']).toBe('AAMkAGI2def');
      expect(data.ids['3']).toBe('AAMkAGI2ghi');
      expect(data.count).toBe(3);
    });

    // WHY: An empty result set (e.g., "no messages found") must not create or
    // overwrite the mapping file — otherwise a stale file from a previous list
    // would be deleted and `#1` would break with a confusing "file not found".
    it('should do nothing for empty array', () => {
      saveResultIds([]);
      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      expect(existsSync(file)).toBe(false);
    });

    // WHY: Callers may pass null/undefined when a Graph API request returns no
    // payload. saveResultIds must be a no-op here — crashing would break the
    // entire list command just because the result-caching step failed.
    it('should do nothing for null/undefined', () => {
      saveResultIds(null);
      saveResultIds(undefined);
      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      expect(existsSync(file)).toBe(false);
    });

    // WHY: Calendar events and other Graph entities may lack an `id` field in
    // certain projections. The mapping must preserve positional indices (so #3
    // still maps to the third item) but leave gaps for id-less items — this
    // keeps the short-ID numbering consistent with the on-screen list order.
    it('should skip items without id', () => {
      const messages = [
        { id: 'AAMkFirst', subject: 'Has ID' },
        { subject: 'No ID' },
        { id: 'AAMkThird', subject: 'Has ID too' },
      ];

      saveResultIds(messages);

      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      const data = JSON.parse(readFileSync(file, 'utf-8'));
      expect(data.ids['1']).toBe('AAMkFirst');
      expect(data.ids['2']).toBeUndefined();
      expect(data.ids['3']).toBe('AAMkThird');
    });

    // WHY: Each `mail list` invocation must replace the previous mapping, not
    // merge with it. Without full replacement, stale IDs from a prior listing
    // would linger (e.g., #2 resolving to a message from yesterday's search).
    // Also verifies count is updated — resolveId uses count for bounds checks.
    it('should overwrite previous results', () => {
      saveResultIds([{ id: 'old1' }, { id: 'old2' }]);
      saveResultIds([{ id: 'new1' }]);

      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      const data = JSON.parse(readFileSync(file, 'utf-8'));
      expect(data.ids['1']).toBe('new1');
      expect(data.ids['2']).toBeUndefined();
      expect(data.count).toBe(1);
    });
  });

  // ── resolveId — read path ──────────────────────────────────────────────
  describe('resolveId', () => {
    // WHY: The canonical usage — `mail read #1` — must expand the hash-prefix
    // form to the full Graph ID. Tests both #1 and #2 to confirm the lookup is
    // index-accurate, not just "returns something".
    it('should resolve #1 to the first saved ID', () => {
      saveResultIds([{ id: 'AAMkFirst' }, { id: 'AAMkSecond' }]);
      expect(resolveId('#1')).toBe('AAMkFirst');
      expect(resolveId('#2')).toBe('AAMkSecond');
    });

    // WHY: For convenience the CLI also accepts `mail read 1` (no hash). This
    // test ensures the bare-number shorthand works identically to the #-prefix
    // form, since users often omit the hash when typing quickly.
    it('should resolve bare number 1 to the first saved ID', () => {
      saveResultIds([{ id: 'AAMkFirst' }]);
      expect(resolveId('1')).toBe('AAMkFirst');
    });

    // WHY: When a user pastes a full Graph ID (e.g., from the web UI or a
    // script), resolveId must return it verbatim — it should never try to
    // interpret a base64 string as a short-ID reference.
    it('should pass through full Graph IDs unchanged', () => {
      const fullId = 'AAMkAGI2TG9jYWwAAAA=';
      expect(resolveId(fullId)).toBe(fullId);
    });

    // WHY: Some commands accept optional IDs. Passing null/undefined through
    // unchanged lets callers distinguish "no ID given" from "ID was invalid"
    // without wrapping every resolveId call in a nullish guard.
    it('should pass through null/undefined', () => {
      expect(resolveId(null)).toBeNull();
      expect(resolveId(undefined)).toBeUndefined();
    });

    // WHY: Short IDs are 1–3 digits (#1 to #999). A 4+ digit number like
    // "1234" is ambiguous — it could be a numeric external ID. The module must
    // treat it as a literal passthrough to avoid false-positive lookups.
    it('should pass through IDs with 4+ digits (not short IDs)', () => {
      expect(resolveId('1234')).toBe('1234');
    });

    // WHY: Boundary test at the upper limit of the short-ID range. A listing
    // with 999 items exercises the largest supported mapping and confirms both
    // the first and last entries resolve correctly — catches off-by-one errors
    // in index arithmetic or premature truncation of the mapping.
    it('should handle ID #999 (max short ID)', () => {
      const messages = Array.from({ length: 999 }, (_, i) => ({ id: `msg-${i + 1}` }));
      saveResultIds(messages);
      expect(resolveId('#999')).toBe('msg-999');
      expect(resolveId('#1')).toBe('msg-1');
    });
  });
});
