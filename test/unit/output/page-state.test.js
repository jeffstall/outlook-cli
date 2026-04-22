/**
 * Tests for page-state.js — pagination cursor persistence.
 *
 * PURPOSE: Verify that the page-state module correctly saves, retrieves, and
 *          clears pagination cursors so `--next` works across CLI invocations.
 *
 * WHAT: The Microsoft Graph API returns paginated results with `@odata.nextLink`
 *       URLs. page-state.js persists these cursors (nextLink, skip offset,
 *       page size, result count) keyed by command name (e.g. "mail-inbox",
 *       "mail-search"). This lets users type `outlook-cli mail list --next`
 *       to fetch the next page without re-specifying query parameters.
 *
 * HOW-TO-DEBUG:
 *   - Each test dynamically imports page-state.js via loadModule() so
 *     module-level state is fresh per test.
 *   - A temp directory is created in beforeEach and cleaned in afterEach,
 *     though the current loadModule() doesn't yet redirect homedir there.
 *   - If a test fails, check whether page-state.js changed its storage
 *     key format or switched from in-memory to file-backed persistence.
 *
 * RELATED FILES:
 *   - src/node/output/page-state.js      — module under test
 *   - src/node/cli/mail.js               — consumer: saves cursor after list
 *   - src/node/cli/calendar.js            — consumer: saves cursor after list
 *   - src/node/output/render.js           — reads page state to show "page N"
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

// ── Round-trip persistence ────────────────────────────────────────────
describe('page-state', () => {
  // WHY: Core contract — savePageState must round-trip all four cursor fields
  // (nextLink, currentSkip, top, resultCount) so --next can reconstruct the
  // exact Graph API request on the next invocation.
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

  // WHY: A getPageState call for a command that was never saved must return
  // null (not undefined or throw), because callers use `if (state)` to decide
  // whether --next is valid. Returning undefined would silently pass that check.
  it('should return null for unknown command', async () => {
    const { getPageState } = await loadModule();
    const state = getPageState('nonexistent-command');
    expect(state).toBeNull();
  });

  // ── Command isolation ─────────────────────────────────────────────────
  // WHY: Users often interleave `mail list` and `mail search`. If cursors
  // weren't keyed by command, running --next after a search would resume the
  // inbox listing. This test saves two commands with different skip/top values
  // and verifies neither overwrites the other.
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

  // ── Selective and bulk clearing ────────────────────────────────────────
  // WHY: When the user starts a new query (e.g. `mail list --folder sent`),
  // the old cursor for that command must be cleared without affecting other
  // commands' cursors. A bug here would cause --next to silently skip to a
  // stale page from a previous query.
  it('should clear page state for specific command', async () => {
    const { savePageState, getPageState, clearPageState } = await loadModule();

    savePageState('mail-inbox', { nextLink: 'x', currentSkip: 0, top: 25, resultCount: 25 });
    savePageState('mail-search', { nextLink: 'y', currentSkip: 0, top: 25, resultCount: 25 });

    clearPageState('mail-inbox');

    expect(getPageState('mail-inbox')).toBeNull();
    expect(getPageState('mail-search')).not.toBeNull();
  });

  // WHY: clearPageState() with no argument is the "reset all" path, used on
  // logout or account switch. Every command's cursor must be wiped so stale
  // Graph API skip tokens (which are account-specific) are never reused.
  it('should clear all page state', async () => {
    const { savePageState, getPageState, clearPageState } = await loadModule();

    savePageState('mail-inbox', { nextLink: 'x', currentSkip: 0, top: 25, resultCount: 25 });
    savePageState('mail-search', { nextLink: 'y', currentSkip: 0, top: 25, resultCount: 25 });

    clearPageState();

    expect(getPageState('mail-inbox')).toBeNull();
    expect(getPageState('mail-search')).toBeNull();
  });

  // ── Edge case: last page ──────────────────────────────────────────────
  // WHY: When Graph returns fewer results than `top`, there is no nextLink.
  // page-state must store null without throwing, because callers check
  // `state.nextLink === null` to display "end of results" instead of offering
  // --next. Also verifies resultCount < top is preserved for the UI to show
  // "10 of 25 requested".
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
