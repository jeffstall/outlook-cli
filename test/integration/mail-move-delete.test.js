/**
 * Integration tests: mail move and delete commands.
 *
 * WHAT THIS TESTS:
 *   - `mail move <id> --folder <target>` — move a message to a different folder
 *   - `mail delete <id>` — soft-delete a message (moves to DeletedItems)
 *   - Structured output from move (returns new message ID in target folder)
 *   - Error: deleting a non-existent message ID (Graph 404)
 *
 * WHY THIS TEST EXISTS:
 *   Move and delete are destructive operations — they change the message's
 *   location and ID. Agents use these for triage workflows (archive, delete,
 *   move to processed folder). Key behaviors to validate:
 *   1. Move returns the NEW message ID (the ID changes when moving between folders)
 *   2. Delete returns a success indicator
 *   3. Non-existent IDs produce clear errors
 *
 * IMPORTANT — ID CHANGES ON MOVE:
 *   When a message is moved to a different folder, Graph assigns it a NEW ID
 *   in the target folder. The old ID becomes invalid. This is a common source
 *   of bugs — if code tries to use the old ID after a move, it gets a 404.
 *   Node.js returns {success: true, newId: "..."}, C# returns the full Graph
 *   response object with {id: "newId", ...}.
 *
 * TEST SETUP:
 *   Each test creates a fresh message (draft→send→wait for delivery) so tests
 *   are independent and don't interfere with each other's messages. This makes
 *   each test take 30–120 seconds due to send + eventual consistency.
 *
 * DEBUGGING FAILURES:
 *   - createAndSendTestMessage times out → Self-send delivery is slow. Check
 *     Graph status and auth. The pollUntil has a 120s timeout.
 *   - Move to Archive fails → Personal accounts may not have an Archive folder.
 *     Check: outlook-cli mail folders --json
 *   - Delete returns exit 0 but no success indicator → Check the JSON shape.
 *     C# may return a different shape than Node.js.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/message-move — move message
 * @see https://learn.microsoft.com/en-us/graph/api/message-delete — delete message
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  pollUntil,
  uniqueSubject,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

/**
 * Helper: create a draft, send it, and wait for delivery.
 * Returns the delivered message ID.
 *
 * Retries up to 2 times if the delivered message disappears (404 from Graph).
 * Exchange can auto-process self-sent messages (spam filter, rules, dedup),
 * causing the message ID to become invalid between search and use.
 */
async function createAndSendTestMessage(label, attempt = 0) {
  const subject = uniqueSubject(`${label}-${attempt}`);
  const draft = await runCliJson([
    'mail', 'draft', '--to', 'me',
    '--subject', subject,
    '--body', `Move/delete test: ${label}`,
  ]);
  const draftId = draft.messageId ?? draft.id;

  await throttle();
  await runCliJson(['mail', 'send', draftId]);

  await throttle();
  const msg = await pollUntil(async () => {
    const results = await runCliJson(['mail', 'search', subject]);
    const list = Array.isArray(results) ? results : results.value ?? [];
    return list.find((m) => m.subject === subject);
  }, { initialDelay: 3000, maxTotal: 120_000 });

  const id = msg.id ?? msg.messageId;

  // Verify the message is still accessible (Exchange may have auto-processed it)
  try {
    await runCliJson(['mail', 'read', id]);
  } catch (err) {
    if (attempt < 2 && /404|not found|ErrorItemNotFound/i.test(err.message)) {
      await throttle();
      return createAndSendTestMessage(label, attempt + 1);
    }
    throw err;
  }

  return { id, subject };
}

/**
 * Helper: perform a mail operation on a freshly created message.
 * If the message disappears (404), creates a new one and retries once.
 */
async function withFreshMessage(label, operationFn) {
  for (let attempt = 0; attempt < 2; attempt++) {
    const { id, subject } = await createAndSendTestMessage(label, attempt);
    try {
      return await operationFn(id, subject);
    } catch (err) {
      if (attempt === 0 && /404|not found|ErrorItemNotFound/i.test(err.message)) {
        await throttle();
        continue;
      }
      throw err;
    }
  }
}

describeE2E('mail move and delete (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const cleanupIds = [];

  afterAll(async () => {
    for (const id of cleanupIds) {
      try {
        await throttle(500);
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort */ }
    }
  }, E2E_SUITE_TIMEOUT);

  // ── mail move ─────────────────────────────────────────────────────────

  it('should move a message to DeletedItems', async () => {
    await withFreshMessage('move-deleted', async (id) => {
      const result = await runCliJson(['mail', 'move', id, '--folder', 'DeletedItems']);
      expect(result.success === true || result.id).toBeTruthy();
      cleanupIds.push(result.newId ?? result.id ?? id);
    });
  }, E2E_SUITE_TIMEOUT);

  it('should move a message to Archive', async () => {
    await withFreshMessage('move-archive', async (id) => {
      const result = await runCliJson(['mail', 'move', id, '--folder', 'Archive']);
      expect(result.success === true || result.id).toBeTruthy();
      cleanupIds.push(result.newId ?? result.id ?? id);
    });
  }, E2E_SUITE_TIMEOUT);

  it('should return structured output from move', async () => {
    await withFreshMessage('move-output', async (id) => {
      const result = await runCliJson(['mail', 'move', id, '--folder', 'DeletedItems']);
      expect(result.id || result.newId || result.messageId).toBeTruthy();
      cleanupIds.push(result.newId ?? result.id ?? id);
    });
  }, E2E_SUITE_TIMEOUT);

  // ── mail delete ───────────────────────────────────────────────────────

  it('should delete a message (soft-delete)', async () => {
    await withFreshMessage('delete-soft', async (id) => {
      const result = await runCliJson(['mail', 'delete', id]);
      expect(result.success === true || result.deleted === true).toBeTruthy();
    });
  }, E2E_SUITE_TIMEOUT);

  it('should return error when deleting a non-existent ID', async () => {
    await throttle();
    const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';
    const result = await runCli(
      ['mail', 'delete', fakeId, '--json', '--yes'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
