/**
 * Integration tests: mail reply and forward commands.
 *
 * WHAT THIS TESTS:
 *   - `mail reply <messageId> --body <text>` — creates a reply draft
 *   - Reply subject prefix: "Re:" is automatically prepended
 *   - `mail forward <messageId> --to <addr> --comment <text>` — creates forward draft
 *   - Forward subject prefix: "Fw:" is automatically prepended
 *   - Error: forward without --to argument
 *
 * WHY THIS TEST EXISTS:
 *   Reply and forward are critical agent operations (e.g., auto-responding,
 *   escalation, delegation). They use different Graph endpoints than draft/send:
 *   - Reply: POST /me/messages/{id}/createReply
 *   - Forward: POST /me/messages/{id}/createForward
 *   Both return a NEW draft message (not a modification of the original).
 *
 * TEST SETUP:
 *   beforeAll creates a "source message" by drafting, sending, and waiting for
 *   delivery. This source message is then used by all reply/forward tests.
 *   This setup can take 30–120 seconds due to send + eventual consistency.
 *
 * CROSS-RUNTIME "me" RESOLUTION:
 *   The forward command uses `--to me` to forward to self. The "me" keyword
 *   must be resolved to the account email address before building the Graph
 *   request. C# had a bug where AliasManager.ResolveRecipients() didn't handle
 *   "me" — fixed to use ResolveRecipientToken() instead.
 *
 * DEBUGGING FAILURES:
 *   - beforeAll times out → Source message send/delivery failed. Check auth.
 *   - "reply draft" fails → createReply endpoint may require specific permissions.
 *   - "Fw:" prefix missing → Graph may use "FW:" or "Fwd:" depending on locale.
 *     The test uses case-insensitive `toLowerCase().toContain('fw:')`.
 *   - forward fails on C# → Check that "me" resolution works in Program.cs
 *     ResolveRecipientToken() method.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/message-createreply — reply
 * @see https://learn.microsoft.com/en-us/graph/api/message-createforward — forward
 */

import { expect, it, beforeAll, afterAll } from 'vitest';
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

describeE2E('mail reply and forward (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const cleanupIds = [];
  let sourceMessageId;
  const sourceSubject = uniqueSubject('reply-fwd-source');

  // ── Seed: create and send a message to test against ───────────────────

  beforeAll(async () => {
    // Create and send a test message
    const draft = await runCliJson([
      'mail', 'draft', '--to', 'me',
      '--subject', sourceSubject,
      '--body', 'Source message for reply/forward E2E tests',
    ]);
    const draftId = draft.messageId ?? draft.id;

    await throttle();
    await runCliJson(['mail', 'send', draftId]);

    // Wait for delivery
    await throttle();
    const msg = await pollUntil(async () => {
      const results = await runCliJson(['mail', 'search', sourceSubject]);
      const list = Array.isArray(results) ? results : results.value ?? [];
      return list.find((m) => m.subject === sourceSubject);
    }, { initialDelay: 3000, maxTotal: 120_000 });

    sourceMessageId = msg.id ?? msg.messageId;
    cleanupIds.push(sourceMessageId);
  }, E2E_SUITE_TIMEOUT);

  afterAll(async () => {
    for (const id of cleanupIds) {
      try {
        await throttle(500);
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort */ }
    }
  }, E2E_SUITE_TIMEOUT);

  // ── reply ──────────────────────────────────────────────────────────────

  it('should create a reply draft', async () => {
    await throttle();
    const result = await runCliJson([
      'mail', 'reply', sourceMessageId, '--body', 'E2E reply test body',
    ]);
    const replyId = result.messageId ?? result.id;
    expect(replyId).toBeTruthy();
    cleanupIds.push(replyId);
  }, E2E_TEST_TIMEOUT);

  it('should create a reply draft with the original subject', async () => {
    await throttle();
    const result = await runCliJson([
      'mail', 'reply', sourceMessageId, '--body', 'Checking subject prefix',
    ]);
    const replyId = result.messageId ?? result.id;
    expect(replyId).toBeTruthy();
    cleanupIds.push(replyId);

    // Read the reply draft and verify subject starts with Re:
    await throttle();
    const detail = await runCliJson(['mail', 'read', replyId]);
    expect(detail.subject.toLowerCase()).toContain('re:');
  }, E2E_TEST_TIMEOUT);

  // ── forward ────────────────────────────────────────────────────────────

  it('should create a forward draft', async () => {
    await throttle();
    const result = await runCliJson([
      'mail', 'forward', sourceMessageId, '--to', 'me', '--comment', 'FYI — E2E test forward',
    ]);
    const forwardId = result.messageId ?? result.id;
    expect(forwardId).toBeTruthy();
    cleanupIds.push(forwardId);
  }, E2E_TEST_TIMEOUT);

  it('should create a forward draft with Fw: subject prefix', async () => {
    await throttle();
    const result = await runCliJson([
      'mail', 'forward', sourceMessageId, '--to', 'me', '--comment', 'Subject check',
    ]);
    const forwardId = result.messageId ?? result.id;
    expect(forwardId).toBeTruthy();
    cleanupIds.push(forwardId);

    await throttle();
    const detail = await runCliJson(['mail', 'read', forwardId]);
    expect(detail.subject.toLowerCase()).toContain('fw:');
  }, E2E_TEST_TIMEOUT);

  it('should fail forward without --to', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'forward', sourceMessageId, '--comment', 'missing to', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|missing/);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
