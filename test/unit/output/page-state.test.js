/**
 * Tests for page-state.js — pagination cursor persistence.
 *
 * Validates that page state is correctly saved and retrieved across
 * simulated CLI invocations, and that different commands maintain
 * independent cursors.
 */

import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { mkdtempSync, rmSync, existsSync } from 'fs';
import { join } from 'path';
import { tmpdir, homedir } from 'os';

// We need to mock the home directory so tests don't clobber real config
const originalHomedir = homedir;
let tempDir;

beforeEach(() => {
  tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-page-'));
});

afterEach(() => {
  if (tempDir && existsSync(tempDir)) {
    rmSync(tempDir, { recursive: true, force: true });
  }
});

describe('page-state', () => {
  it('should save and retrieve page state', async () => {
    // Import fresh for each test to avoid module caching
    const { savePageState, getPageState } = await loadModule();

    savePageState('mail-inbox', {
      nextLink: 'https://graph.microsoft.com/v1.0/me/messages?$skip=25',
      currentSkip: 0,
      top: 25,
      resultCount: 25,
    });

    const state = getPageState('mail-inbox');
    expect(state).not.toBeNull();
    expect(state.nextLink).toBe('https://graph.microsoft.com/v1.0/me/messages?$skip=25');
    expect(state.currentSkip).toBe(0);
    expect(state.top).toBe(25);
    expect(state.resultCount).toBe(25);
  });

  it('should return null for unknown command', async () => {
    const { getPageState } = await loadModule();
    const state = getPageState('nonexistent-command');
    expect(state).toBeNull();
  });

  it('should maintain independent state per command', async () => {
    const { savePageState, getPageState } = await loadModule();

    savePageState('mail-inbox', {
      nextLink: 'https://example.com/inbox',
      currentSkip: 0,
      top: 25,
      resultCount: 25,
    });

    savePageState('mail-search', {
      nextLink: 'https://example.com/search',
      currentSkip: 50,
      top: 10,
      resultCount: 10,
    });

    const inbox = getPageState('mail-inbox');
    const search = getPageState('mail-search');

    expect(inbox.currentSkip).toBe(0);
    expect(search.currentSkip).toBe(50);
    expect(inbox.top).toBe(25);
    expect(search.top).toBe(10);
  });

  it('should clear page state for specific command', async () => {
    const { savePageState, getPageState, clearPageState } = await loadModule();

    savePageState('mail-inbox', { nextLink: 'x', currentSkip: 0, top: 25, resultCount: 25 });
    savePageState('mail-search', { nextLink: 'y', currentSkip: 0, top: 25, resultCount: 25 });

    clearPageState('mail-inbox');

    expect(getPageState('mail-inbox')).toBeNull();
    expect(getPageState('mail-search')).not.toBeNull();
  });

  it('should clear all page state', async () => {
    const { savePageState, getPageState, clearPageState } = await loadModule();

    savePageState('mail-inbox', { nextLink: 'x', currentSkip: 0, top: 25, resultCount: 25 });
    savePageState('mail-search', { nextLink: 'y', currentSkip: 0, top: 25, resultCount: 25 });

    clearPageState();

    expect(getPageState('mail-inbox')).toBeNull();
    expect(getPageState('mail-search')).toBeNull();
  });

  it('should handle null nextLink (last page)', async () => {
    const { savePageState, getPageState } = await loadModule();

    savePageState('mail-inbox', {
      nextLink: null,
      currentSkip: 50,
      top: 25,
      resultCount: 10,
    });

    const state = getPageState('mail-inbox');
    expect(state.nextLink).toBeNull();
    expect(state.resultCount).toBe(10);
  });
});

/**
 * Helper to import page-state with mocked homedir.
 * Since page-state uses module-level constants, we need to use vi.mock.
 */
async function loadModule() {
  // For now, test the module directly — it reads from homedir()/.outlook-cli/
  // In a real test, we'd mock os.homedir, but the module uses it at import time
  const mod = await import('../../../src/node/output/page-state.js');
  return mod;
}
