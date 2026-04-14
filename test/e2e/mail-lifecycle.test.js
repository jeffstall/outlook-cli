/**
 * E2E mail lifecycle tests.
 *
 * Full cycle: draft → send → receive → read → flag → mark-read → move → search → cleanup.
 * All mail is sent to the test account itself (self-send).
 */

import { expect, it } from 'vitest';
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

describeE2E('mail lifecycle (E2E)', () => {
  // Shared state across ordered tests
  let subject;
  let draftId;
  let receivedId;
  let testFolderName;

  // ── 1. Create a draft ─────────────────────────────────────────────────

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

  it('lists drafts and finds the new draft', async () => {
    await throttle();

    const drafts = await runCliJson(['mail', 'inbox', '--folder', 'Drafts']);
    const list = Array.isArray(drafts) ? drafts : drafts.value ?? [];
    const found = list.find((m) => m.subject === subject);

    expect(found).toBeTruthy();
    expect(found.id ?? found.messageId).toBe(draftId);
  }, E2E_TEST_TIMEOUT);

  // ── 3. Send the draft ─────────────────────────────────────────────────

  it('sends the draft', async () => {
    await throttle();

    const result = await runCliJson(['mail', 'send', draftId]);
    expect(result.success).toBe(true);
    expect(result.sent).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── 4. Wait for delivery ──────────────────────────────────────────────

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

  it('reads the received message and verifies the body', async () => {
    await throttle();

    const detail = await runCliJson(['mail', 'read', receivedId]);
    expect(detail.subject).toBe(subject);
    expect(detail.body?.content ?? detail.body ?? '').toContain('E2E lifecycle test body');
  }, E2E_TEST_TIMEOUT);

  // ── 6. Flag the message ───────────────────────────────────────────────

  it('flags the message', async () => {
    await throttle();

    const result = await runCliJson(['mail', 'flag', receivedId]);
    expect(result.success).toBe(true);
    expect(result.flagged).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── 7. Mark as read ───────────────────────────────────────────────────

  it('marks the message as read', async () => {
    await throttle();

    const result = await runCliJson(['mail', 'mark-read', receivedId]);
    expect(result.success).toBe(true);
    expect(result.isRead).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── 8. Move to a test folder ──────────────────────────────────────────

  it('moves the message to a test folder', async () => {
    await throttle();
    testFolderName = 'outlook-cli-e2e-tests';

    const result = await runCliJson(['mail', 'move', receivedId, '--folder', testFolderName]);
    expect(result.success).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── 9. Search for message by subject ──────────────────────────────────

  it('finds the message via search', async () => {
    await throttle();

    const results = await runCliJson(['mail', 'search', subject]);
    const list = Array.isArray(results) ? results : results.value ?? [];
    const found = list.find((m) => m.subject === subject);

    expect(found).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  // ── 10. Cleanup ───────────────────────────────────────────────────────

  it('deletes the test message', async () => {
    await throttle();

    // Best-effort cleanup — search for any messages with our subject
    const results = await runCliJson(['mail', 'search', subject]);
    const list = Array.isArray(results) ? results : results.value ?? [];

    for (const msg of list) {
      const id = msg.id ?? msg.messageId;
      if (id) {
        await throttle(500);
        // Use raw runCli because delete may not return JSON
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 30_000 });
      }
    }
    // If delete isn't available, the test folder keeps messages isolated
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
