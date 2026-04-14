/**
 * E2E tests for mail draft creation and send commands.
 *
 * Covers:
 *   - Creating a draft via `mail draft`
 *   - Sending a draft via `mail send`
 *   - Error: sending a non-existent message ID
 *   - Error: sending an already-sent message
 */

import { expect, it, describe, afterAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  pollUntil,
  uniqueSubject,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

describeE2E('mail send (E2E)', () => {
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
    });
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
