/**
 * Integration tests: mail draft creation and send commands.
 *
 * WHAT THIS TESTS:
 *   - `mail draft` — creating a draft message (POST /me/messages)
 *   - `mail send <draftId>` — sending a draft (POST /me/messages/{id}/send)
 *   - Verifying sent messages arrive in the inbox (eventual consistency)
 *   - Error: sending a non-existent message ID (Graph 404)
 *   - Error: sending an already-sent message (Graph 404, draft no longer exists)
 *
 * WHY THIS TEST EXISTS:
 *   Draft→send is the primary workflow for agents composing email. These tests
 *   validate both the happy path and critical error paths:
 *   1. Draft creation returns a usable message ID
 *   2. Draft appears in the Drafts folder (confirming persistence)
 *   3. Sending the draft delivers it (confirmed via inbox search)
 *   4. Sending a non-existent ID returns a clear error (not a crash)
 *   5. Double-sending the same draft returns a clear error (draft is consumed by send)
 *
 * IMPORTANT — DOUBLE-SEND SEMANTICS:
 *   When you send a draft, Graph DELETES the draft from the Drafts folder and
 *   creates a new message in SentItems. The original draftId becomes invalid.
 *   Attempting to send the same ID again should return HTTP 404, which the CLI
 *   must translate into a non-zero exit code with an error message.
 *
 * DEBUGGING FAILURES:
 *   - "creates a draft" fails → Auth problem or missing Mail.ReadWrite scope
 *   - "draft appears in Drafts" fails → The draft was created but folder listing
 *     doesn't find it. Check folder name mapping ("Drafts" not "Draft").
 *   - "message arrives in inbox" times out → Self-send delivery can take up to
 *     2 minutes. Graph needs to process send + route + index for search.
 *   - "double-send" unexpectedly succeeds (exit 0) → The CLI is not propagating
 *     the Graph 404 error. Check error handling in mail send command.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-post-messages — create draft
 * @see https://learn.microsoft.com/en-us/graph/api/message-send — send draft
 */

import { expect, it, describe, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  pollUntil,
  uniqueSubject,
  assertAuthReady,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

describeE2E('mail send (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // ── Draft creation ────────────────────────────────────────────────────

  describe('mail draft', () => {
    let draftId;
    const subject = uniqueSubject('draft-create');

    it('creates a draft and returns an id', async () => {
      const result = await runCliJson([
        'mail', 'draft',
        '--to', 'me',
        '--subject', subject,
        '--body', 'Draft creation E2E test',
      ]);

      draftId = result.messageId ?? result.id;
      expect(draftId).toBeTruthy();
      expect(result.success ?? true).toBeTruthy();
    }, E2E_TEST_TIMEOUT);

    it('draft appears in the Drafts folder', async () => {
      await throttle();

      const drafts = await runCliJson(['mail', 'inbox', '--folder', 'Drafts']);
      const list = Array.isArray(drafts) ? drafts : drafts.value ?? [];
      const found = list.find((m) => m.subject === subject);

      expect(found).toBeTruthy();
    }, E2E_TEST_TIMEOUT);

    // Cleanup: delete the draft so it doesn't linger
    afterAll(async () => {
      if (draftId) {
        await runCli(['mail', 'delete', draftId, '--json', '--yes'], { timeout: 30_000 }).catch(
          () => {},
        );
      }
    }, E2E_SUITE_TIMEOUT);
  });

  // ── Send ──────────────────────────────────────────────────────────────

  describe('mail send', () => {
    let draftId;
    let sentSubject;

    it('creates and sends a draft to self', async () => {
      sentSubject = uniqueSubject('send');

      const draft = await runCliJson([
        'mail', 'draft',
        '--to', 'me',
        '--subject', sentSubject,
        '--body', 'Send E2E test',
      ]);

      draftId = draft.messageId ?? draft.id;
      expect(draftId).toBeTruthy();

      await throttle();

      const sendResult = await runCliJson(['mail', 'send', draftId]);
      expect(sendResult.success).toBe(true);
      expect(sendResult.sent).toBe(true);
    }, E2E_TEST_TIMEOUT);

    it('message arrives in inbox', async () => {
      await throttle();

      const msg = await pollUntil(async () => {
        const results = await runCliJson(['mail', 'search', sentSubject]);
        const list = Array.isArray(results) ? results : results.value ?? [];
        return list.find((m) => m.subject === sentSubject);
      }, { initialDelay: 3000, maxTotal: 120_000 });

      expect(msg).toBeTruthy();

      // Cleanup
      const id = msg.id ?? msg.messageId;
      if (id) {
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 30_000 }).catch(
          () => {},
        );
      }
    }, E2E_TEST_TIMEOUT);
  });

  // ── Error cases ───────────────────────────────────────────────────────

  describe('error handling', () => {
    it('returns a clear error when sending a non-existent message ID', async () => {
      const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';

      const result = await runCli(
        ['mail', 'send', fakeId, '--json', '--yes'],
        { timeout: 30_000 },
      );

      expect(result.code).not.toBe(0);

      // The error output (stdout or stderr) should contain a meaningful message
      const output = result.stdout + result.stderr;
      expect(output).toBeTruthy();

      // Try to parse as JSON error
      try {
        const parsed = JSON.parse(result.stdout);
        expect(parsed.error ?? parsed.message ?? parsed.code).toBeTruthy();
      } catch {
        // If not JSON, just verify there's some error text
        expect(output.length).toBeGreaterThan(0);
      }
    }, E2E_TEST_TIMEOUT);

    it('returns a clear error when sending an already-sent message', async () => {
      // Create and send a draft first
      const subject = uniqueSubject('double-send');

      const draft = await runCliJson([
        'mail', 'draft',
        '--to', 'me',
        '--subject', subject,
        '--body', 'Double-send E2E test',
      ]);
      const draftId = draft.messageId ?? draft.id;
      expect(draftId).toBeTruthy();

      await throttle();
      await runCliJson(['mail', 'send', draftId]);
      await throttle();

      // Attempt to send the same ID again — it should fail
      const result = await runCli(
        ['mail', 'send', draftId, '--json', '--yes'],
        { timeout: 30_000 },
      );

      expect(result.code).not.toBe(0);

      const output = result.stdout + result.stderr;
      expect(output).toBeTruthy();

      // Cleanup: find and delete the delivered message
      try {
        const results = await runCliJson(['mail', 'search', subject]);
        const list = Array.isArray(results) ? results : results.value ?? [];
        for (const msg of list) {
          const id = msg.id ?? msg.messageId;
          if (id) {
            await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 30_000 }).catch(
              () => {},
            );
          }
        }
      } catch {
        // Best-effort cleanup
      }
    }, E2E_TEST_TIMEOUT);
  });
}, E2E_SUITE_TIMEOUT);
