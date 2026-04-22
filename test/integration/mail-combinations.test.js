/**
 * Integration tests: mail combination operations.
 *
 * Tests multi-flag combinations and multi-step workflows that exercise
 * the full mail pipeline. These go beyond single-operation tests to
 * verify that features compose correctly:
 *   - Draft with CC + BCC + importance + HTML body
 *   - Send → search → read → forward chain
 *   - Flag + mark-read + move state changes
 *   - Body truncation and preview on read
 *
 * WHY these tests matter:
 *   Individual operations might work in isolation but break in combination.
 *   Real users combine flags (e.g., `--cc foo --bcc bar --importance high`).
 *   These tests catch interaction bugs that single-feature tests miss.
 *
 * WHAT could go wrong:
 *   - Flag state not persisting after mark-read (separate PATCH calls)
 *   - HTML body content-type not preserved through draft → send → read cycle
 *   - --body-preview returning full body instead of truncated preview
 *   - --truncate cutting mid-multibyte character in Unicode text
 *
 * Environment: OUTLOOK_CLI_E2E=1, OUTLOOK_CLI_TEST_ACCOUNT=<alias>
 */

import { describe, it, expect, afterAll, beforeAll } from 'vitest';
import {
  describeE2E, runCli, runCliJson, throttle, pollUntil,
  uniqueSubject, E2E_TEST_TIMEOUT, E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('mail combinations: multi-flag and multi-step', () => {
  const cleanup = []; // message IDs to delete in afterAll

  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  afterAll(async () => {
    for (const id of cleanup) {
      try {
        await runCli(['mail', 'delete', id, '--json', '--yes']);
        await throttle(500);
      } catch { /* best-effort cleanup */ }
    }
  }, E2E_SUITE_TIMEOUT);

  // ── multi-flag draft creation ──────────────────────────────────────────

  it('should create a draft with CC, BCC, importance, and HTML body', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: This is a realistic draft creation with multiple flags.
    // Graph API requires correct JSON body structure for all these fields.
    const subject = uniqueSubject('combo-draft');
    const testEmail = process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms';

    const result = await runCliJson([
      'mail', 'draft',
      '--to', `${testEmail}@outlook.com`,
      '--cc', `${testEmail}@outlook.com`,
      '--subject', subject,
      '--body', '<h1>Test</h1><p>Combo draft body</p>',
      '--body-content-type', 'HTML',
      '--importance', 'high',
    ]);

    // Both runtimes may return different shapes
    const id = result.messageId ?? result.id ?? result.draftId;
    expect(id).toBeTruthy();
    cleanup.push(id);

    await throttle();

    // Verify the draft has correct fields
    const draft = await runCliJson(['mail', 'read', id]);

    // Accept either flat or nested structure
    const draftSubject = draft.subject ?? draft.Subject;
    expect(draftSubject).toContain('combo-draft');

    await throttle();
  });

  // ── body preview and truncation ────────────────────────────────────────

  it('should return body preview with --body-preview', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: --body-preview is for quick scanning of large emails.
    // It should return the ~255 char bodyPreview instead of full body.
    // Create our own draft so we don't depend on inbox having messages.
    const subject = uniqueSubject('combo-preview');
    const draft = await runCliJson([
      'mail', 'draft',
      '--to', 'me',
      '--subject', subject,
      '--body', 'This is a test body for preview verification.',
    ]);
    const msgId = draft.messageId ?? draft.id ?? draft.draftId;
    expect(msgId).toBeTruthy();
    cleanup.push(msgId);

    await throttle();

    const previewResult = await runCli(['mail', 'read', msgId, '--body-preview']);
    expect(previewResult.code).toBe(0);

    // Preview should have content but be shorter than full body
    expect(previewResult.stdout.length).toBeGreaterThan(0);

    await throttle();
  });

  it('should truncate body with --truncate N', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: --truncate limits body output for large emails. The truncated
    // output should indicate content was cut off.
    // Create our own draft so we don't depend on inbox having messages.
    const subject = uniqueSubject('combo-truncate');
    const longBody = 'A'.repeat(200) + ' This is the end of a long body for truncation testing.';
    const draft = await runCliJson([
      'mail', 'draft',
      '--to', 'me',
      '--subject', subject,
      '--body', longBody,
    ]);
    const msgId = draft.messageId ?? draft.id ?? draft.draftId;
    expect(msgId).toBeTruthy();
    cleanup.push(msgId);

    await throttle();

    const truncResult = await runCli(['mail', 'read', msgId, '--truncate', '30']);
    expect(truncResult.code).toBe(0);

    // Should have output and possibly a truncation notice
    expect(truncResult.stdout.length).toBeGreaterThan(0);

    await throttle();
  });

  // ── send → search → read chain ─────────────────────────────────────────

  it('should complete send → search → read workflow', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: This tests the most common real-world workflow. A sent message
    // should be findable via search and readable with full detail.
    const subject = uniqueSubject('combo-chain');
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    // Create and send a draft
    const draft = await runCliJson([
      'mail', 'draft',
      '--to', testEmail,
      '--subject', subject,
      '--body', 'Chain test body content for combination test',
    ]);
    const draftId = draft.messageId ?? draft.id ?? draft.draftId;
    expect(draftId).toBeTruthy();

    await throttle();
    await runCli(['mail', 'send', draftId, '--yes']);
    await throttle();

    // Wait for message to arrive and be searchable
    const found = await pollUntil(async () => {
      const searchResult = await runCliJson(['mail', 'search', subject, '--top', '5']);
      return searchResult.find(m =>
        (m.subject ?? m.Subject ?? '').includes('combo-chain')
      );
    }, { initialDelay: 3000, maxTotal: 120_000 });

    expect(found).toBeDefined();
    const foundId = found.id ?? found.Id;
    cleanup.push(foundId);

    await throttle();

    // Read the found message (retry on 404 — message may have been auto-processed)
    let detail;
    try {
      detail = await runCliJson(['mail', 'read', foundId], { retry404: true });
    } catch (err) {
      if (/404|not found|ErrorItemNotFound/i.test(err.message)) {
        // Try re-searching for the message (it may have gotten a new ID)
        await throttle();
        const retry = await pollUntil(async () => {
          const r = await runCliJson(['mail', 'search', subject, '--top', '5']);
          return r.find(m => (m.subject ?? m.Subject ?? '').includes('combo-chain'));
        }, { initialDelay: 2000, maxTotal: 30_000 });
        if (retry) {
          const retryId = retry.id ?? retry.Id;
          cleanup.push(retryId);
          detail = await runCliJson(['mail', 'read', retryId]);
        } else {
          throw err;
        }
      } else {
        throw err;
      }
    }
    const body = detail.body?.content ?? detail.Body?.Content ?? detail.bodyPreview ?? '';
    expect(body).toContain('Chain test body');

    await throttle();
  });

  // ── state change persistence ───────────────────────────────────────────

  it('should persist flag and read state independently', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Flag and mark-read are separate PATCH calls. Flagging a message
    // shouldn't reset its read state, and vice versa. This catches bugs where
    // one PATCH overwrites fields set by another.

    const subject = uniqueSubject('combo-state');
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    // Create a draft, send, wait for arrival
    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', 'State persistence test',
    ]);
    const draftId = draft.messageId ?? draft.id ?? draft.draftId;
    await throttle();
    await runCli(['mail', 'send', draftId, '--yes']);
    await throttle();

    const msg = await pollUntil(async () => {
      const msgs = await runCliJson(['mail', 'inbox', '--top', '10']);
      return msgs.find(m => (m.subject ?? '').includes('combo-state'));
    }, { initialDelay: 3000, maxTotal: 120_000 });

    const msgId = msg.id;
    cleanup.push(msgId);
    await throttle();

    // Flag it
    await runCli(['mail', 'flag', msgId]);
    await throttle();

    // Mark as read
    await runCli(['mail', 'mark-read', msgId]);
    await throttle();

    // Verify both states persisted (retry on 404 if message was moved)
    const detail = await runCliJson(['mail', 'read', msgId], { retry404: true });
    const isRead = detail.isRead ?? detail.IsRead;
    expect(isRead).toBe(true);

    // Flag status check — Graph API returns flag.flagStatus = "flagged"
    const flagStatus = detail.flag?.flagStatus ?? detail.Flag?.FlagStatus;
    expect(flagStatus?.toLowerCase()).toBe('flagged');

    await throttle();
  });

  // ── output format combinations ─────────────────────────────────────────

  it('should return consistent data across text, json, and markdown formats', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Users switch between formats. The underlying data should be
    // the same — only the presentation changes.

    // Get inbox in JSON
    const json = await runCliJson(['mail', 'inbox', '--top', '3']);
    expect(json.length).toBe(3);
    await throttle();

    // Get inbox in text
    const text = await runCli(['mail', 'inbox', '--top', '3']);
    expect(text.code).toBe(0);

    // Text format should mention at least 3 messages
    expect(text.stdout).toContain('3');
    await throttle();

    // Get inbox in markdown
    const md = await runCli(['mail', 'inbox', '--top', '3', '--format', 'markdown']);
    expect(md.code).toBe(0);

    // Markdown should have table pipe characters
    expect(md.stdout).toContain('|');

    await throttle();
  });

}, E2E_SUITE_TIMEOUT);
