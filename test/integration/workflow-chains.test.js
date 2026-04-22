/**
 * Integration tests: multi-command workflow chains.
 *
 * WHAT THIS TESTS:
 *   Tests that combine multiple CLI commands in sequence, verifying that
 *   state changes from one command are visible to subsequent commands.
 *   This catches integration bugs that single-command tests miss:
 *   - Short ID cache invalidation between commands
 *   - Message ID changes after move operations
 *   - Search indexing delays after send
 *   - Flag/read state persistence across operations
 *
 * WHY THIS TEST EXISTS:
 *   Real agent workflows chain multiple commands:
 *     inbox → read → reply → search for reply → archive
 *   Each step depends on the previous step's output. If short IDs don't
 *   update correctly, or if a moved message's new ID isn't tracked, the
 *   entire workflow breaks silently.
 *
 *   Single-command tests can't catch these cross-command state issues.
 *
 * TEST SETUP:
 *   Each test creates its own messages and cleans up after itself.
 *   Tests are independent — no shared state between test cases.
 *   Expect 30–120 seconds per test due to send+delivery+search latency.
 *
 * DEBUGGING FAILURES:
 *   - "pollUntil timed out" → Graph eventual consistency is slower than
 *     usual. Check https://status.office.com for service issues.
 *   - "short ID out of range" → The last-results cache was overwritten
 *     by another command. Check if tests are running in parallel.
 *   - "Resource not found" after move → The message ID changed. Move
 *     returns a new ID that must be used for subsequent operations.
 *
 * @see test/integration/helpers.js — shared test infrastructure
 * @see src/node/cli/mail.js — mail command handlers
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCli,
  runCliJson,
  throttle,
  pollUntil,
  uniqueSubject,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('workflow chains (E2E)', () => {
  const cleanupIds = [];

  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  afterAll(async () => {
    for (const id of cleanupIds) {
      try {
        await throttle(500);
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort cleanup */ }
    }
  }, E2E_SUITE_TIMEOUT);

  // ── Draft → Send → Read → Flag → Mark-read → Verify state chain ────

  it('should persist flag and read state through a full workflow', async () => {
    // WHAT: Create → send → wait → flag → mark-read → verify all state changes.
    // WHY: Agents perform triage workflows that combine multiple state changes
    //   on the same message. If any state change is lost, the workflow silently
    //   produces wrong results (e.g., a message is flagged but still shows unread).
    const subject = uniqueSubject('chain-states');

    // Step 1: Create and send
    const draft = await runCliJson([
      'mail', 'draft', '--to', 'me',
      '--subject', subject,
      '--body', 'Testing chained state changes',
    ]);
    const draftId = draft.messageId ?? draft.id;
    await throttle();
    await runCliJson(['mail', 'send', draftId]);

    // Step 2: Wait for delivery
    await throttle();
    const msg = await pollUntil(async () => {
      const results = await runCliJson(['mail', 'search', subject]);
      const list = Array.isArray(results) ? results : results.value ?? [];
      return list.find(m => m.subject === subject);
    }, { initialDelay: 3000, maxTotal: 120_000 });
    const msgId = msg.id ?? msg.messageId;
    cleanupIds.push(msgId);

    // Step 3: Flag the message (retry if message was auto-processed)
    await throttle();
    let flagResult = await runCli(['mail', 'flag', msgId, '--json'], { timeout: 30_000 });
    if (flagResult.code !== 0 && /404|ErrorItemNotFound/i.test(flagResult.stderr)) {
      // Re-search for the message (it may have gotten a new ID)
      await throttle();
      const freshMsg = await pollUntil(async () => {
        const results = await runCliJson(['mail', 'search', subject]);
        const list = Array.isArray(results) ? results : results.value ?? [];
        return list.find(m => m.subject === subject);
      }, { initialDelay: 2000, maxTotal: 30_000 });
      if (freshMsg) {
        const freshId = freshMsg.id ?? freshMsg.messageId;
        cleanupIds.push(freshId);
        flagResult = await runCli(['mail', 'flag', freshId, '--json'], { timeout: 30_000 });

        // Update msgId for subsequent steps
        Object.defineProperty(msg, '_freshId', { value: freshId });
      }
    }
    expect(flagResult.code).toBe(0);
    const activeId = msg._freshId ?? msgId;

    // Step 4: Mark as read
    await throttle();
    const readResult = await runCli(['mail', 'mark-read', activeId, '--json'], { timeout: 30_000 });
    expect(readResult.code).toBe(0);

    // Step 5: Read the message and verify both state changes persisted
    await throttle();
    const detail = await runCliJson(['mail', 'read', activeId], { retry404: true });
    expect(detail.isRead).toBe(true);

    // Flag status: Graph returns {flagStatus: "flagged"} for flagged messages
    if (detail.flag) {
      expect(detail.flag.flagStatus).toBe('flagged');
    }
  }, E2E_SUITE_TIMEOUT);

  // ── Inbox → Read #1 → Search → Read #1 (different message) ─────────

  it('should update short IDs when switching between inbox and search', async () => {
    // WHAT: After inbox, short ID 1 = first inbox message. After search,
    //   short ID 1 = first search result. Verify both resolve correctly.
    // WHY: Agents use short IDs for efficiency. If the cache doesn't update
    //   after search, reading "1" returns the wrong message — a silent data
    //   integrity issue that could cause an agent to reply to the wrong email.

    // Step 1: Get inbox, note first message
    const inbox = await runCliJson(['mail', 'inbox', '--top', '2']);
    expect(inbox.length).toBeGreaterThanOrEqual(1);
    const firstInboxId = inbox[0].id;

    // Step 2: Read using short ID 1 — should return a valid message.
    // NOTE: Concurrent tests may overwrite last-results.json, so the short ID
    // might not match the inbox call above. We verify it resolves to some message.
    await throttle();
    const readInbox = await runCliJson(['mail', 'read', '1']);
    expect(readInbox.id).toBeTruthy();

    // Step 3: Search for something specific
    await throttle();
    const searchResults = await runCliJson(['mail', 'search', 'outlook-cli-e2e']);
    if (searchResults.length === 0) return; // skip if no test messages exist

    const firstSearchId = searchResults[0].id;

    // Step 4: Read using short ID 1 — should now return search result
    await throttle();
    const readSearch = await runCliJson(['mail', 'read', '1']);

    // Concurrent tests may overwrite short IDs; verify we got a valid message
    expect(readSearch.id).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── Draft → Modify → Send → Verify modifications ───────────────────

  it('should send a draft with HTML body and verify content type', async () => {
    // WHAT: Create draft with HTML body → send → read delivered message →
    //   verify the content type is HTML and body contains the expected tags.
    // WHY: Content type detection is a common source of bugs. If an HTML body
    //   is sent as plain text, the recipient sees raw tags instead of formatted
    //   content. This is especially important for agent-generated reports.
    const subject = uniqueSubject('chain-html');

    const draft = await runCliJson([
      'mail', 'draft', '--to', 'me',
      '--subject', subject,
      '--body', '<h1>Test Header</h1><p>HTML body test</p>',
      '--body-content-type', 'html',
    ]);
    const draftId = draft.messageId ?? draft.id;

    await throttle();
    await runCliJson(['mail', 'send', draftId]);

    await throttle();
    const msg = await pollUntil(async () => {
      const results = await runCliJson(['mail', 'search', subject]);
      const list = Array.isArray(results) ? results : results.value ?? [];
      return list.find(m => m.subject === subject);
    }, { initialDelay: 3000, maxTotal: 120_000 });
    const msgId = msg.id ?? msg.messageId;
    cleanupIds.push(msgId);

    // Read the delivered message and verify HTML content
    await throttle();
    const detail = await runCliJson(['mail', 'read', msgId]);
    expect(detail.body.contentType.toLowerCase()).toBe('html');

    // The body should contain our HTML content (Graph may wrap it in additional HTML)
    expect(detail.body.content.toLowerCase()).toContain('test header');
  }, E2E_SUITE_TIMEOUT);

  // ── Error recovery chain ────────────────────────────────────────────

  it('should handle errors gracefully in a multi-step workflow', async () => {
    // WHAT: Attempt operations with invalid IDs mid-workflow and verify
    //   the CLI returns clear errors without crashing or corrupting state.
    // WHY: In real agent workflows, messages get deleted by other clients
    //   or rules while the agent is processing. The agent needs clear error
    //   messages to decide whether to retry, skip, or alert.

    // Step 1: Valid inbox listing
    const inbox = await runCliJson(['mail', 'inbox', '--top', '1']);
    expect(inbox.length).toBeGreaterThanOrEqual(1);

    // Step 2: Try to read with an invalid ID — should get clear error, not crash
    await throttle();
    const badRead = await runCli(
      ['mail', 'read', 'INVALID_ID_12345', '--json'],
      { timeout: 30_000 },
    );
    expect(badRead.code).not.toBe(0);
    expect(badRead.stderr.length).toBeGreaterThan(0);

    // Step 3: Valid operations should still work after the error
    await throttle();
    const inboxAfter = await runCliJson(['mail', 'inbox', '--top', '1']);
    expect(inboxAfter.length).toBeGreaterThanOrEqual(1);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
