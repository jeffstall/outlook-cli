/**
 * Tests for the local short-ID mapping (last-results.js).
 *
 * Validates that:
 * - saveResultIds() persists a mapping of 1-based indices to full Graph IDs
 * - resolveId() resolves #N and N to the correct full ID
 * - resolveId() passes through full Graph IDs unchanged
 * - Edge cases: empty arrays, missing file, corrupt JSON, boundary IDs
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

  describe('saveResultIds', () => {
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

    it('should do nothing for empty array', () => {
      saveResultIds([]);
      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      expect(existsSync(file)).toBe(false);
    });

    it('should do nothing for null/undefined', () => {
      saveResultIds(null);
      saveResultIds(undefined);
      const file = join(tempDir, '.outlook-cli', 'last-results.json');
      expect(existsSync(file)).toBe(false);
    });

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

  describe('resolveId', () => {
    it('should resolve #1 to the first saved ID', () => {
      saveResultIds([{ id: 'AAMkFirst' }, { id: 'AAMkSecond' }]);
      expect(resolveId('#1')).toBe('AAMkFirst');
      expect(resolveId('#2')).toBe('AAMkSecond');
    });

    it('should resolve bare number 1 to the first saved ID', () => {
      saveResultIds([{ id: 'AAMkFirst' }]);
      expect(resolveId('1')).toBe('AAMkFirst');
    });

    it('should pass through full Graph IDs unchanged', () => {
      const fullId = 'AAMkAGI2TG9jYWwAAAA=';
      expect(resolveId(fullId)).toBe(fullId);
    });

    it('should pass through null/undefined', () => {
      expect(resolveId(null)).toBeNull();
      expect(resolveId(undefined)).toBeUndefined();
    });

    it('should pass through IDs with 4+ digits (not short IDs)', () => {
      expect(resolveId('1234')).toBe('1234');
    });

    it('should handle ID #999 (max short ID)', () => {
      const messages = Array.from({ length: 999 }, (_, i) => ({ id: `msg-${i + 1}` }));
      saveResultIds(messages);
      expect(resolveId('#999')).toBe('msg-999');
      expect(resolveId('#1')).toBe('msg-1');
    });
  });
});
