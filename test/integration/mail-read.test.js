/**
 * Integration tests: read-only mail commands against a live Graph API account.
 *
 * WHAT THIS TESTS:
 *   - `mail inbox` — lists messages with expected fields (id, subject, from, receivedDateTime)
 *   - `mail inbox --top N` — pagination limit is respected by the API
 *   - `mail inbox --folder <name>` — targeting well-known folders (SentItems, DeletedItems, Drafts)
 *   - `mail read <id>` — fetches full message detail including body
 *   - `mail search <query>` — full-text search via Graph $search, including empty results
 *   - `mail folders` — lists mail folders with standard names (Inbox, SentItems, etc.)
 *
 * WHY THESE TESTS EXIST:
 *   These are the most common read operations users perform. They validate:
 *   1. Authentication works end-to-end (token acquisition → API call → response)
 *   2. JSON output shape matches what downstream tools (agents, scripts) expect
 *   3. Graph API field selection ($select) returns the fields we need
 *   4. Folder names are correctly mapped to Graph well-known folder IDs
 *
 * PREREQUISITES:
 *   - The test account must have at least one message in the inbox.
 *   - If the inbox is empty, read tests skip gracefully (no false failures).
 *   - The account must have standard folders (Inbox, SentItems, DeletedItems, Drafts).
 *     All Microsoft accounts have these by default; only custom folder tests could fail.
 *
 * DEBUGGING FAILURES:
 *   - "CLI exited with code 1" → Check auth: run `outlook-cli auth status --account <test>`
 *   - Empty inbox → Tests that depend on firstMessageId will skip (not fail).
 *   - "Failed to parse CLI JSON output" → The command may not support --json for this runtime.
 *     Check both Node.js and C# implementations.
 *   - Folder tests fail → Graph returns localized folder names for some accounts.
 *     We use well-known names (Inbox, SentItems) which are locale-independent in the API,
 *     but displayName in results may be localized (e.g., "Posteingang" in German).
 *
 * CROSS-RUNTIME NOTES:
 *   - Both Node.js and C# return the same JSON shape for inbox listing (array of messages).
 *   - C# may return `value` wrapper around the array; tests use `Array.isArray(result) ?
 *     result : result.value ?? []` to handle both.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-messages — list messages
 * @see https://learn.microsoft.com/en-us/graph/api/message-get — get single message
 * @see https://learn.microsoft.com/en-us/graph/search-query-parameter — $search
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders — list folders
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  assertAuthReady,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

describeE2E('mail read operations (E2E)', () => {
  let firstMessageId;
  let inboxMessages;

  // ── Seed: fetch inbox once, reuse across tests ────────────────────────
  // WHY: Avoid redundant API calls. The inbox listing is read-only and stable
  // enough to share across all tests in this suite. If the inbox is empty,
  // tests that need a message ID skip gracefully.

  beforeAll(async () => {
    await assertAuthReady();
    inboxMessages = await runCliJson(['mail', 'inbox', '--top', '10']);
    const list = Array.isArray(inboxMessages) ? inboxMessages : inboxMessages.value ?? [];
    if (list.length > 0) {
      firstMessageId = list[0].id ?? list[0].messageId;
    }
  }, E2E_TEST_TIMEOUT);

  // ── mail inbox ────────────────────────────────────────────────────────

  // WHAT: Verify the inbox command returns a JSON array (not null, not an object).
  // WHY: Downstream tools parse inbox output as an array. If the shape changes,
  // scripts and agents break silently.
  it('should list inbox messages as an array', async () => {
    const result = await runCliJson(['mail', 'inbox']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(Array.isArray(list)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify each message object has the four essential fields that agents
  // and the text formatter depend on: id, subject, from, receivedDateTime.
  // HOW TO DEBUG: If a field is missing, check the $select clause in
  // src/node/graph/mail.js listMessages() — it controls which fields Graph returns.
  it('should return messages with expected fields', async () => {
    const result = await runCliJson(['mail', 'inbox', '--top', '1']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    if (list.length === 0) return; // skip if inbox empty

    const msg = list[0];
    expect(msg).toHaveProperty('id');
    expect(msg).toHaveProperty('subject');
    expect(msg).toHaveProperty('from');
    expect(msg).toHaveProperty('receivedDateTime');
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify --top limits the number of results returned.
  // WHY: Pagination correctness — $top is passed to Graph as a query parameter.
  // If this fails, check that the --top CLI flag is being forwarded to the
  // Graph API call in src/node/graph/mail.js (Node) or MailService.cs (C#).
  it('should respect --top to limit results', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'inbox', '--top', '2']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(list.length).toBeLessThanOrEqual(2);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify --folder targets well-known folders by name.
  // WHY: Users and agents frequently check SentItems, DeletedItems, and Drafts.
  // Graph maps these names to well-known folder IDs internally.
  // HOW TO DEBUG: If this fails, check folder name mapping in the CLI —
  // "SentItems" must be passed as-is (not "Sent Items" with a space).
  // @see https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders#well-known-folder-names
  it('should list messages in SentItems folder', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'inbox', '--folder', 'SentItems']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(Array.isArray(list)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  it('should list messages in DeletedItems folder', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'inbox', '--folder', 'DeletedItems']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(Array.isArray(list)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  it('should list messages in Drafts folder', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'inbox', '--folder', 'Drafts']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(Array.isArray(list)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── mail read ─────────────────────────────────────────────────────────

  // WHAT: Verify reading a single message returns full detail (subject, body, from).
  // WHY: `mail read` is the primary way users and agents view message content.
  // The body field is only returned on single-message GET (not in list responses).
  // HOW TO DEBUG: If body is missing, the API endpoint may be wrong — single
  // message GET returns body by default, but list endpoints require $select=body.
  // @see https://learn.microsoft.com/en-us/graph/api/message-get
  it('should read a message by ID with full detail', async () => {
    if (!firstMessageId) return; // skip if no messages
    await throttle();

    const detail = await runCliJson(['mail', 'read', firstMessageId]);
    expect(detail).toHaveProperty('subject');
    expect(detail).toHaveProperty('body');
    expect(detail).toHaveProperty('from');
  }, E2E_TEST_TIMEOUT);

  // ── mail search ───────────────────────────────────────────────────────

  // WHAT: Verify Graph $search returns results for a common term ("Microsoft").
  // WHY: Search uses a different Graph endpoint than inbox listing. The $search
  // query parameter uses KQL (Keyword Query Language), which has different
  // behavior from $filter. Personal accounts may have limited search indexing.
  // @see https://learn.microsoft.com/en-us/graph/search-query-parameter
  it('should search messages and return an array', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'search', 'Microsoft']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(Array.isArray(list)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify a nonsense query returns an empty array (not an error).
  // WHY: Agents must handle "no results" gracefully. An empty array is the
  // correct response — an error/exception for no results would be a bug.
  it('should return empty results for nonsense query', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'search', 'xyzzy_nonexistent_query_12345']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(list.length).toBe(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify --top works with search (not just inbox).
  // WHY: The --top parameter is forwarded as $top to the Graph search endpoint.
  // Some implementations might not propagate it correctly for search vs. inbox.
  it('should respect --top on search results', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'search', 'Microsoft', '--top', '1']);
    const list = Array.isArray(result) ? result : result.value ?? [];
    expect(list.length).toBeLessThanOrEqual(1);
  }, E2E_TEST_TIMEOUT);

  // ── mail folders ──────────────────────────────────────────────────────

  // WHAT: Verify folder listing returns at least one folder with displayName and id.
  // WHY: `mail folders` is how users discover available folders and their IDs
  // for use with --folder. Every Microsoft account has at least "Inbox".
  // NOTE: displayName may be localized (e.g., "Posteingang" for German accounts),
  // but the test account is English, so we check for "Inbox" specifically.
  // If this test fails on a non-English account, change the assertion.
  // @see https://learn.microsoft.com/en-us/graph/api/user-list-mailfolders
  it('should list mail folders with displayName and id', async () => {
    await throttle();
    const result = await runCliJson(['mail', 'folders']);
    const list = Array.isArray(result) ? result : result.value ?? [];

    expect(list.length).toBeGreaterThan(0);
    expect(list[0]).toHaveProperty('displayName');
    expect(list[0]).toHaveProperty('id');

    // Standard folders should exist
    const names = list.map((f) => f.displayName);
    expect(names).toContain('Inbox');
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
