/**
 * Integration tests: full mail lifecycle against a live Graph API account.
 *
 * WHAT THIS TESTS:
 *   The complete happy-path lifecycle of a mail message:
 *     draft → verify in Drafts folder → send → wait for delivery →
 *     read full detail → flag → mark as read → move to folder →
 *     search by subject → cleanup (delete)
 *
 *   This is the single most important integration test file — it exercises
 *   every major mail operation in sequence, validating that the output of
 *   one command can be piped into the next (e.g., draft ID → send → received ID → read).
 *
 * WHY THIS TEST EXISTS:
 *   Unit tests mock the Graph API, so they can't catch:
 *   1. Authentication flow failures (token acquisition, refresh)
 *   2. Graph API request body format changes (field names, nesting)
 *   3. Eventual consistency issues (sent mail not immediately searchable)
 *   4. Cross-runtime JSON shape differences between Node.js and C#
 *   5. Real-world error responses from Microsoft (throttling, server errors)
 *
 * HOW IT WORKS:
 *   Tests run IN ORDER (vitest runs them sequentially within a describe block).
 *   Each test depends on shared state (subject, draftId, receivedId) set by
 *   the previous test. If an early test fails, later tests will fail too —
 *   this is intentional, as it mirrors the real workflow dependency chain.
 *
 * DEBUGGING FAILURES:
 *   - "creates a draft" fails → Auth problem. Run: outlook-cli auth status --account <test>
 *   - "sends the draft" fails → Draft may not exist (previous test failed), or
 *     Graph rejected the send (check error message for permissions/scope issues)
 *   - "receives the sent message" times out → Eventual consistency. Graph may
 *     take up to 2 minutes to index a self-sent message for search. The
 *     pollUntil has a 120s timeout. If it exceeds that, Graph is unusually slow
 *     or the message wasn't sent successfully. Check SentItems folder manually.
 *   - "flags the message" fails with wrong JSON shape → Cross-runtime issue.
 *     Node.js returns {success: true, flagged: true}. C# returns the raw Graph
 *     response {flag: {flagStatus: "flagged"}, ...}. Test accepts both.
 *   - "deletes the test message" fails → Message may already be deleted (moved
 *     to DeletedItems in an earlier test). This is best-effort cleanup.
 *
 * CROSS-RUNTIME NOTES:
 *   Flag, mark-read, and move operations return DIFFERENT JSON shapes:
 *     Node.js:  { success: true, flagged: true }
 *     C#:       { id: "AAMk...", flag: { flagStatus: "flagged" }, ... }
 *   Tests use: expect(result.success === true || result.flag?.flagStatus === 'flagged')
 *   See agents/COMMON-PITFALLS.md for the full list of shape differences.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-post-messages — create draft
 * @see https://learn.microsoft.com/en-us/graph/api/message-send — send message
 * @see https://learn.microsoft.com/en-us/graph/api/message-update — flag, mark-read
 * @see https://learn.microsoft.com/en-us/graph/api/message-move — move to folder
 * @see https://learn.microsoft.com/en-us/graph/api/message-delete — delete
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  pollUntil,
  uniqueSubject,
  refreshMessageId,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('mail lifecycle (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // Shared state across ordered tests
  let subject;
  let draftId;
  let receivedId;
  let testFolderName;

  // ── 1. Create a draft ─────────────────────────────────────────────────
  // WHAT: Create a draft message addressed to self ("me").
  // WHY: This is the first step in every mail workflow. The draft is NOT sent
  //   yet — it lives in the Drafts folder. We capture the draftId for use in
  //   subsequent tests (send, verify, cleanup).
  // GRAPH API: POST /me/messages with {subject, body, toRecipients}
  // EXPECTED: Returns a JSON object with a messageId (Node.js) or id (C#).
  it('creates a draft with a unique subject', async () => {
    subject = uniqueSubject('lifecycle');

    const result = await runCliJson([
      'mail', 'draft',
      '--to', 'me',
      '--subject', subject,
      '--body', `E2E lifecycle test body – ${subject}`,
    ]);

    expect(result).toBeTruthy();

    // The draft command returns a success object; extract the message id.
    draftId = result.messageId ?? result.id;
    expect(draftId).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 2. List drafts & verify ───────────────────────────────────────────
  // WHAT: Verify the draft appears in the Drafts folder with the correct subject.
  // WHY: Confirms that POST /me/messages actually persisted the draft, and that
  //   listing a specific folder (--folder Drafts) works correctly. If the draft
  //   doesn't appear, either the create failed silently or folder targeting is broken.
  // HOW TO DEBUG: If this fails, check that step 1 succeeded (draftId is set).
  //   Also verify the Drafts folder name — it must be "Drafts" (not "Draft").
  it('lists drafts and finds the new draft', async () => {
    await throttle();

    const drafts = await runCliJson(['mail', 'inbox', '--folder', 'Drafts']);
    const list = Array.isArray(drafts) ? drafts : drafts.value ?? [];
    const found = list.find((m) => m.subject === subject);

    expect(found).toBeTruthy();
    expect(found.id ?? found.messageId).toBe(draftId);
  }, E2E_TEST_TIMEOUT);

  // ── 3. Send the draft ─────────────────────────────────────────────────
  // WHAT: Send the draft message via POST /me/messages/{id}/send.
  // WHY: Sending moves the message from Drafts to SentItems and delivers it to
  //   all recipients (in this case, self). The draft ID becomes invalid after
  //   sending — the message gets a new ID in the recipient's inbox.
  // EXPECTED: { success: true, sent: true } — both runtimes agree on this shape.
  // HOW TO DEBUG: If this fails with a 404, the draftId is wrong or the draft
  //   was already sent/deleted. If 403, check Mail.Send permission scope.
  it('sends the draft', async () => {
    await throttle();

    const result = await runCliJson(['mail', 'send', draftId]);
    expect(result.success).toBe(true);
    expect(result.sent).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── 4. Wait for delivery ──────────────────────────────────────────────
  // WHAT: Poll until the sent message appears in the inbox via search.
  // WHY: Self-sent messages have eventual consistency — Graph needs time to:
  //   1. Process the send operation
  //   2. Route the message back to the sender's inbox
  //   3. Index the message for search ($search endpoint)
  //   This typically takes 3–30 seconds, but can take up to 2 minutes under load.
  // HOW: pollUntil searches for the exact subject (set in step 1), retrying
  //   with exponential backoff up to 120 seconds total.
  // HOW TO DEBUG: If this times out after 120s:
  //   1. Check SentItems manually: outlook-cli mail inbox --folder SentItems
  //   2. Search manually: outlook-cli mail search "<subject>"
  //   3. Graph indexing delays are common for personal accounts; try again.
  //   4. If the subject doesn't match, uniqueSubject() includes a timestamp
  //      that changes per run — make sure you're searching the right one.
  it('receives the sent message in the inbox', async () => {
    await throttle();

    const msg = await pollUntil(async () => {
      const inbox = await runCliJson(['mail', 'search', subject]);
      const list = Array.isArray(inbox) ? inbox : inbox.value ?? [];

      // Look for the delivered copy (not the draft)
      return list.find((m) => m.subject === subject);
    }, { initialDelay: 3000, maxTotal: 120_000 });

    receivedId = msg.id ?? msg.messageId;
    expect(receivedId).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 5. Read the received message ──────────────────────────────────────
  // WHAT: Fetch full message detail by ID, verify subject and body content.
  // WHY: Confirms GET /me/messages/{id} returns the complete message, including
  //   the body field (which is not returned in list/search responses by default).
  //   Also validates that the body content survived the send/delivery round-trip.
  // NOTE: body.content may be HTML-wrapped even if the original was plain text.
  //   We check with toContain() rather than exact match for this reason.
  // RESILIENCE: Exchange may auto-process self-sent messages (spam filter, dedup,
  //   rules), reassigning the ID between search and read. refreshMessageId validates
  //   the ID and re-searches by subject if the message moved.
  it('reads the received message and verifies the body', async () => {
    await throttle();

    // WHY: Exchange may have auto-processed the message since step 4 found it.
    // Validate the ID is still valid; if not, re-search by subject.
    receivedId = await refreshMessageId(receivedId, subject) ?? receivedId;

    const detail = await runCliJson(['mail', 'read', receivedId], { retry404: true });
    expect(detail.subject).toBe(subject);
    expect(detail.body?.content ?? detail.body ?? '').toContain('E2E lifecycle test body');
  }, E2E_TEST_TIMEOUT);

  // ── 6. Flag the message ───────────────────────────────────────────────
  // WHAT: Set the follow-up flag on a message via PATCH /me/messages/{id}.
  // WHY: Flagging is used by agents to mark messages for later processing.
  // CROSS-RUNTIME: Node.js returns {success: true, flagged: true}.
  //   C# returns the full Graph response: {flag: {flagStatus: "flagged"}, ...}.
  //   The assertion accepts both shapes.
  // RESILIENCE: refreshMessageId handles Exchange auto-processing between steps.
  // @see https://learn.microsoft.com/en-us/graph/api/message-update
  it('flags the message', async () => {
    await throttle();

    // WHY: Exchange background processing can invalidate IDs between test steps.
    // Re-validate before each mutating operation to avoid false 404 failures.
    receivedId = await refreshMessageId(receivedId, subject) ?? receivedId;

    const result = await runCliJson(['mail', 'flag', receivedId]);

    // Node.js: {success, flagged}, C#: Graph response with flag.flagStatus
    expect(result.success === true || result.flag?.flagStatus === 'flagged').toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 7. Mark as read ───────────────────────────────────────────────────
  // WHAT: Set isRead=true on the message via PATCH /me/messages/{id}.
  // WHY: Agents mark messages as read after processing to avoid re-processing.
  // CROSS-RUNTIME: Same shape difference as flag — Node.js wraps, C# returns raw.
  // RESILIENCE: refreshMessageId handles Exchange auto-processing between steps.
  it('marks the message as read', async () => {
    await throttle();

    // WHY: Same Exchange auto-processing risk as flag — validate before PATCH.
    receivedId = await refreshMessageId(receivedId, subject) ?? receivedId;

    const result = await runCliJson(['mail', 'mark-read', receivedId]);

    // Node.js: {success, isRead}, C#: Graph response with isRead field
    expect(result.success === true || result.isRead === true).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 8. Move to a test folder ──────────────────────────────────────────
  // WHAT: Move the message to DeletedItems via POST /me/messages/{id}/move.
  // WHY: Tests the move command which agents use for triage (archive, delete, etc.).
  //   DeletedItems is used instead of a custom folder because it always exists.
  // IMPORTANT: After a move, the message gets a NEW Graph ID in the target folder.
  //   The old ID is no longer valid. Node.js returns the new ID in {newId},
  //   C# returns the full moved message object with {id: newId}.
  // RESILIENCE: refreshMessageId handles Exchange auto-processing between steps.
  // @see https://learn.microsoft.com/en-us/graph/api/message-move
  it('moves the message to Deleted Items', async () => {
    await throttle();

    // WHY: One final ID validation before the move — the message may have been
    // auto-moved by Exchange rules between mark-read and this step.
    receivedId = await refreshMessageId(receivedId, subject) ?? receivedId;

    const result = await runCliJson(['mail', 'move', receivedId, '--folder', 'DeletedItems']);

    // Node.js: {success: true}, C#: the moved message object with id
    expect(result.success === true || result.id).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 9. Search for message by subject ──────────────────────────────────
  // WHAT: Search by the unique subject to verify the message is still findable.
  // WHY: After a move, the message should still appear in cross-folder search.
  //   Graph $search searches across all folders by default (not just inbox).
  //   If this fails after the move, it could indicate that search doesn't
  //   cover DeletedItems, which would be a Graph behavior change to document.
  it('finds the message via search', async () => {
    await throttle();

    const results = await runCliJson(['mail', 'search', subject]);
    const list = Array.isArray(results) ? results : results.value ?? [];
    const found = list.find((m) => m.subject === subject);

    expect(found).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 10. Cleanup ───────────────────────────────────────────────────────
  // WHAT: Delete all messages matching our unique subject line.
  // WHY: Test hygiene — prevent the test account from accumulating thousands
  //   of "[outlook-cli-e2e]" messages over time. Uses search to find all copies
  //   (the original may have been duplicated by move operations).
  // NOTE: This is best-effort — if cleanup fails, stale messages remain but
  //   don't affect future test runs (each run uses a unique timestamp in the subject).
  it('deletes the test message', async () => {
    await throttle();

    // Best-effort cleanup — search for any messages with our subject
    const results = await runCliJson(['mail', 'search', subject]);
    const list = Array.isArray(results) ? results : results.value ?? [];

    for (const msg of list) {
      const id = msg.id ?? msg.messageId;
      if (id) {
        await throttle(500);
        await runCliJson(['mail', 'delete', id]);
      }
    }
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
