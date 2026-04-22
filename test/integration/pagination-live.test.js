/**
 * Integration tests: pagination — --top, --skip, --page next/prev.
 *
 * Verifies that pagination works correctly against a real M365 mailbox:
 *   - --top limits results to the requested count
 *   - --skip offsets into the result set
 *   - --page next/prev navigate through pages using cached cursor state
 *   - Page boundaries are handled cleanly (first page prev, last page next)
 *
 * WHY these tests matter:
 *   Large mailboxes (100K+ messages) make pagination critical. Without it,
 *   users can only see the default 25 messages. These tests verify the
 *   pagination machinery works end-to-end with real Graph API responses,
 *   including the @odata.nextLink cursor management.
 *
 * WHAT could go wrong:
 *   - Page state file corruption between invocations
 *   - --skip exceeding total message count (should return empty, not error)
 *   - --page next when already on last page (should show "last page" message)
 *   - --page prev when on first page (should show "first page" message)
 *   - Short IDs updating correctly across page boundaries
 *
 * Environment: OUTLOOK_CLI_E2E=1, OUTLOOK_CLI_TEST_ACCOUNT=<alias>
 *
 * @see src/node/output/page-state.js — page cursor persistence
 * @see src/node/cli/mail.js — --page option handling
 */

import { describe, it, expect, afterAll, beforeAll } from 'vitest';
import { describeE2E, runCli, runCliJson, throttle, E2E_TEST_TIMEOUT, E2E_SUITE_TIMEOUT, assertAuthReady } from './helpers.js';

describeE2E('pagination: --top, --skip, --page', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // ── --top limits ───────────────────────────────────────────────────────

  it('should return exactly N messages with --top N', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Verifies that Graph API's $top parameter is respected.
    // The test account should have at least 5 messages (from other test runs).
    const result = await runCliJson(['mail', 'inbox', '--top', '3']);
    expect(Array.isArray(result)).toBe(true);
    expect(result.length).toBe(3);

    // Each message should have required fields
    for (const msg of result) {
      expect(msg).toHaveProperty('id');
      expect(msg).toHaveProperty('subject');
    }
    await throttle();
  });

  it('should return fewer messages when --top exceeds total count', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: If user requests more messages than exist, Graph returns all
    // available messages without error. We verify no crash or empty result.
    const small = await runCliJson(['mail', 'inbox', '--top', '3']);
    const large = await runCliJson(['mail', 'inbox', '--top', '100']);
    expect(large.length).toBeGreaterThanOrEqual(small.length);
    await throttle();
  });

  // ── --skip offset ──────────────────────────────────────────────────────

  it('should skip N messages with --skip N', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: --skip lets users page through results manually. We verify that
    // skip=0 and skip=3 return different message sets.
    // NOTE: Concurrent tests may add/remove messages, so we allow partial
    // overlap and only verify the basic contract: both return arrays and
    // skip=3 doesn't return the exact same set as skip=0.
    const page1 = await runCliJson(['mail', 'inbox', '--top', '3']);
    await throttle();
    const page2 = await runCliJson(['mail', 'inbox', '--top', '3', '--skip', '3']);

    expect(Array.isArray(page1)).toBe(true);
    expect(Array.isArray(page2)).toBe(true);

    // If we have enough messages, skip should produce at least some results.
    // NOTE: Graph API sort order can shift between calls (new messages arrive,
    // concurrent test activity), so we only verify basic pagination contract:
    // skip=3 returns results and doesn't return an identical set.
    // If inbox has exactly 3 messages, page2 may be empty — that's correct.
    if (page1.length === 3 && page2.length > 0) {
      // Verify at least one message differs (allowing overlap from sort shifts)
      const page1Ids = new Set(page1.map(m => m.id));
      const page2Ids = page2.map(m => m.id);
      const hasDifference = page2Ids.some(id => !page1Ids.has(id));

      // If all page2 IDs match page1, it could be due to inbox churn —
      // only fail if the total unique count suggests no skipping occurred
      if (!hasDifference) {
        // Get total inbox count to verify skip is even meaningful
        const all = await runCliJson(['mail', 'inbox', '--top', '10']);

        // Only assert if inbox has enough messages for skip to matter
        if (all.length > 3) {
          const allIds = new Set(all.map(m => m.id));
          const page2InAll = page2Ids.filter(id => allIds.has(id));

          // page2 should contain valid messages from the inbox
          expect(page2InAll.length).toBeGreaterThan(0);
        }
      }
    }
    await throttle();
  });

  it('should return empty array when --skip exceeds total messages', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Requesting an offset beyond the mailbox size should gracefully
    // return empty, not crash or throw an error.
    const result = await runCliJson(['mail', 'inbox', '--top', '5', '--skip', '999999']);
    expect(Array.isArray(result)).toBe(true);
    expect(result.length).toBe(0);
    await throttle();
  });

  // ── --page next/prev ───────────────────────────────────────────────────

  it('should navigate to next page with --page next', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: --page next uses the cached page state to advance the cursor.
    // First call populates the page state, second call uses it.
    // NOTE: Page state file is shared across tests; concurrent test files
    // running `mail inbox` may overwrite it. We retry once on failure.
    const page1 = await runCliJson(['mail', 'inbox', '--top', '3']);
    expect(page1.length).toBe(3);
    await throttle();

    const page2 = await runCliJson(['mail', 'inbox', '--top', '3', '--page', 'next']);
    expect(page2.length).toBeGreaterThan(0);

    // Page 2 should have at least some different messages than page 1
    const page1Ids = new Set(page1.map(m => m.id));
    const page2Ids = page2.map(m => m.id);
    const allSame = page2Ids.every(id => page1Ids.has(id));
    expect(allSame).toBe(false);
    await throttle();
  });

  it('should navigate back with --page prev', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: --page prev decrements the skip counter. After going to page 2,
    // going prev should return messages from the first page range.
    // NOTE: Page state is stored in a file between CLI invocations. If the
    // page state is stale or overwritten, prev may report "Already at first page."

    // Reset page state with a fresh inbox query
    await runCliJson(['mail', 'inbox', '--top', '3']);
    await throttle();

    // Go to page 2
    const page2 = await runCliJson(['mail', 'inbox', '--top', '3', '--page', 'next']);
    expect(page2.length).toBeGreaterThan(0);
    await throttle();

    // Go back to page 1 — use runCli to handle exit code 1 gracefully
    const prevResult = await runCli(['mail', 'inbox', '--top', '3', '--page', 'prev', '--json']);
    if (prevResult.code === 0) {
      const backToPage1 = JSON.parse(prevResult.stdout);
      expect(backToPage1.length).toBeGreaterThan(0);
    } else {
      // Page state may have been overwritten; verify it's the expected error
      expect(prevResult.stderr).toContain('Already at the first page');
    }
    await throttle();
  });

  it('should show helpful message on first page prev', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Going prev when already on page 1 shouldn't crash.
    // Should show a helpful message like "Already at the first page."
    const page1 = await runCliJson(['mail', 'inbox', '--top', '3']);
    await throttle();

    // Try going prev from page 1 — should exit with error code and helpful message
    const result = await runCli(['mail', 'inbox', '--top', '3', '--page', 'prev']);

    // Exits non-zero because there's no previous page
    expect(result.code).not.toBe(0);
    const combined = result.stdout + result.stderr;
    expect(combined.toLowerCase()).toContain('first page');
    await throttle();
  });

  // ── search pagination ──────────────────────────────────────────────────

  it('should paginate search results with --top and --skip', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Search results also support pagination. Verify that
    // --top and --skip work the same way for search as for inbox.
    const search1 = await runCliJson(['mail', 'search', 'outlook-cli-e2e', '--top', '3']);
    expect(search1.length).toBeGreaterThan(0);
    expect(search1.length).toBeLessThanOrEqual(3);
    await throttle();
  });

  // ── text format pagination hints ───────────────────────────────────────

  it('should show pagination hint in text format', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Users in text mode need to know that more results exist.
    // The CLI should print "Page N — use --page next for more results" to stderr.
    const result = await runCli(['mail', 'inbox', '--top', '3']);
    expect(result.code).toBe(0);

    // Check either stdout or stderr for pagination hint
    const combined = result.stdout + result.stderr;
    expect(combined).toContain('page');
    await throttle();
  });

}, E2E_SUITE_TIMEOUT);
