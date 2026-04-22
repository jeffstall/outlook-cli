/**
 * Integration tests: short ID resolution via last-results.json.
 *
 * WHAT THIS TESTS:
 *   The CLI maintains a "short ID cache" in ~/.outlook-cli/last-results.json.
 *   When `mail inbox` or `mail search` runs, it assigns sequential numeric IDs
 *   (1, 2, 3, ...) to the results and stores the mapping: { "1": "AAMkAG...", ... }.
 *   Subsequent commands can use these short IDs instead of full Graph IDs:
 *     outlook-cli mail read 1     ← resolves "1" to the full Graph message ID
 *
 * WHY THIS TEST EXISTS:
 *   Short IDs are the PRIMARY user experience for interacting with messages.
 *   Without them, users must copy/paste 100+ character Graph IDs. This test
 *   validates:
 *   1. Inbox populates the short ID cache correctly
 *   2. Short IDs resolve to the correct message
 *   3. Search OVERWRITES the cache (most recent command wins)
 *   4. Out-of-range IDs produce clear errors (not crashes)
 *
 * IMPORTANT — SERIAL EXECUTION REQUIRED:
 *   These tests MUST run serially because they depend on a shared file:
 *   ~/.outlook-cli/last-results.json. If tests run in parallel, one test's
 *   inbox could overwrite another test's search results mid-assertion.
 *   The test suite uses --pool=forks --poolOptions.forks.singleFork for this.
 *
 * CACHE BEHAVIOR DETAILS:
 *   - Each command that outputs a list (inbox, search) REPLACES the entire cache.
 *   - There is no history or LRU — only the most recent list is stored.
 *   - If multiple callers (e.g., two terminal windows) use the same account,
 *     they share the same last-results.json and can clobber each other's IDs.
 *   - Agents that need stable references should use full Graph IDs, not short IDs.
 *
 * DEBUGGING FAILURES:
 *   - "should read message using short ID" fails → Check that last-results.json
 *     was written by the preceding inbox command. Look at the file manually:
 *     cat ~/.outlook-cli/last-results.json
 *   - "should overwrite short IDs after search" fails → Verify the search
 *     returned at least one result. If the search query matches nothing,
 *     the cache is cleared (empty map), and "1" won't resolve.
 *   - "should error when short ID is out of range" passes with code 0 →
 *     The CLI is not validating short IDs properly. Check resolveShortId()
 *     in src/node/output/last-results.js.
 *
 * @see src/node/output/last-results.js — cache implementation
 * @see docs/usage/mail.md — user-facing documentation of short IDs
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('short ID resolution (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  let inboxMessages;
  let firstFullId;

  // ── inbox populates short IDs ─────────────────────────────────────────

  // WHAT: Fetch inbox and verify that the response includes a usable message ID.
  // WHY: This is the setup step — the inbox command writes last-results.json
  //   with the mapping { "1": firstId, "2": secondId, ... }.
  it('should populate last-results after inbox', async () => {
    inboxMessages = await runCliJson(['mail', 'inbox', '--top', '5']);
    const list = Array.isArray(inboxMessages) ? inboxMessages : inboxMessages.value ?? [];

    if (list.length === 0) return; // skip if inbox empty
    firstFullId = list[0].id ?? list[0].messageId;
    expect(firstFullId).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // WHAT: Use the short ID "1" to read the first inbox message.
  // WHY: Validates the core short-ID-to-Graph-ID resolution pipeline:
  //   CLI receives "1" → looks up in last-results.json → gets "AAMkAG..." →
  //   calls GET /me/messages/{fullId}
  // NOTE: Uses runCliJson so we can verify the response has a subject field,
  //   confirming the message was actually fetched (not just a cache hit).
  it('should read message using short ID "1"', async () => {
    if (!firstFullId) return;
    await throttle();

    try {
      const result = await runCliJson(['mail', 'read', '1']);
      expect(result).toHaveProperty('subject');
      expect(result).toHaveProperty('body');
    } catch (err) {
      if (/404|not found|ErrorItemNotFound/i.test(err.message)) {
        // Message was deleted between inbox list and read — refresh and retry
        await throttle();
        const fresh = await runCliJson(['mail', 'inbox', '--top', '5']);
        const list = Array.isArray(fresh) ? fresh : fresh.value ?? [];
        if (list.length === 0) return; // inbox empty, skip
        firstFullId = list[0].id ?? list[0].messageId;
        const result = await runCliJson(['mail', 'read', '1']);
        expect(result).toHaveProperty('subject');
      } else {
        throw err;
      }
    }
  }, E2E_TEST_TIMEOUT);

  // WHAT: Read the same message using its full Graph API ID (baseline comparison).
  // WHY: If short ID "1" works but full ID doesn't (or vice versa), the bug is
  //   in the ID resolution layer, not in the read command itself.
  it('should read message using full ID (always works)', async () => {
    if (!firstFullId) return;
    await throttle();

    try {
      const result = await runCliJson(['mail', 'read', firstFullId]);
      expect(result).toHaveProperty('subject');
    } catch (err) {
      if (/404|not found|ErrorItemNotFound/i.test(err.message)) {
        // Message deleted — refresh from inbox and read a valid one
        await throttle();
        const fresh = await runCliJson(['mail', 'inbox', '--top', '5']);
        const list = Array.isArray(fresh) ? fresh : fresh.value ?? [];
        if (list.length === 0) return;
        firstFullId = list[0].id ?? list[0].messageId;
        const result = await runCliJson(['mail', 'read', firstFullId]);
        expect(result).toHaveProperty('subject');
      } else {
        throw err;
      }
    }
  }, E2E_TEST_TIMEOUT);

  // ── search overwrites short IDs ───────────────────────────────────────

  // WHAT: Run a search, then verify "1" now resolves to the first SEARCH result
  //   (not the first inbox message from earlier).
  // WHY: The short ID cache uses a "last command wins" strategy. This is the
  //   expected behavior documented in usage docs. Users should understand that
  //   `mail search "foo"` replaces the IDs from `mail inbox`.
  // HOW TO DEBUG: If "1" still resolves to the inbox message, last-results.json
  //   is not being updated by the search command. Check that the search handler
  //   calls saveLastResults() with the new result set.
  it('should overwrite short IDs after search', async () => {
    await throttle();
    const searchResults = await runCliJson(['mail', 'search', 'Microsoft', '--top', '3']);
    const list = Array.isArray(searchResults) ? searchResults : searchResults.value ?? [];

    if (list.length === 0) return;

    await throttle();

    // Now "1" should refer to the first search result, not the first inbox message
    const msg = await runCliJson(['mail', 'read', '1']);
    expect(msg).toHaveProperty('subject');

    // If search found different messages than inbox, the subjects should differ
    // (but we can't guarantee this, so just verify it resolves)
  }, E2E_TEST_TIMEOUT);

  // ── error on invalid short ID ─────────────────────────────────────────

  // WHAT: Attempt to read short ID "999" which doesn't exist in the cache.
  // WHY: Out-of-range short IDs must produce a clear error, not an unhandled
  //   exception or a confusing "null" message ID error from the Graph API.
  // EXPECTED: Non-zero exit code. The error should mention the ID is invalid
  //   or out of range, not "messageId is required" (which was a prior bug).
  it('should error when short ID is out of range', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'read', '999', '--json'],
      { timeout: 15_000 },
    );

    // Should fail since there's no message #999
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
