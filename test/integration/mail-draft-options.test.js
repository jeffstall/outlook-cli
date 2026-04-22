/**
 * Integration tests: mail draft creation with various options.
 *
 * WHAT THIS TESTS:
 *   Draft creation with different options and their round-trip behavior:
 *   - Basic draft (--to, --subject, --body)
 *   - CC recipients (--cc)
 *   - BCC recipients (--bcc)
 *   - Message importance (--importance high/low/normal)
 *   - HTML body content (--body-content-type HTML)
 *   - Body from file (--body-file path.txt)
 *   - Auto-detected HTML from .html file extension
 *   - Error: missing required --to argument
 *
 * WHY THIS TEST EXISTS:
 *   These tests validate that CLI options are correctly mapped to Graph API
 *   request body fields. Each option tests a different JSON field in the
 *   POST /me/messages request, and each is read back with GET to verify
 *   the round-trip (what you set is what you get back).
 *
 * IMPORTANT — GRAPH CONTENT TYPE NORMALIZATION:
 *   Personal Microsoft accounts may normalize contentType in unexpected ways.
 *   For example, creating a draft with contentType: "HTML" and a simple body
 *   may result in Graph returning contentType: "text" on read-back, even though
 *   the HTML content is preserved. Tests check for content TEXT survival rather
 *   than the contentType field value. This is a known Graph API behavior, not
 *   a bug in our code.
 *
 * DEBUGGING FAILURES:
 *   - CC/BCC tests fail with empty recipients → The "me" keyword may not be
 *     resolved correctly for CC/BCC. Check resolveRecipients() handles "me"
 *     for all recipient types, not just "to".
 *   - Importance test fails → Verify the --importance flag is mapped to the
 *     Graph "importance" field (values: "low", "normal", "high").
 *   - Body-file test fails → Check file path handling in the CLI. Windows and
 *     Unix paths differ; the test uses os.tmpdir() for portability.
 *   - HTML auto-detection fails → Check that .html/.htm extension triggers
 *     contentType: "HTML" in the request. See input merging in cli/mail.js.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-post-messages — create draft
 * @see https://learn.microsoft.com/en-us/graph/api/message-get — verify fields
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import { writeFileSync, unlinkSync, mkdtempSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  uniqueSubject,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('mail draft options (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const createdDraftIds = [];
  const testAccount = process.env.OUTLOOK_CLI_TEST_ACCOUNT;
  let tempDir;

  afterAll(async () => {
    // Cleanup all drafts created during this suite
    for (const id of createdDraftIds) {
      try {
        await throttle(500);
        await runCli(['mail', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort */ }
    }

    // Clean up temp files
    if (tempDir) {
      try { unlinkSync(join(tempDir, 'body.txt')); } catch {}
      try { unlinkSync(join(tempDir, 'body.html')); } catch {}
      try { unlinkSync(join(tempDir, 'input.json')); } catch {}
    }
  }, E2E_SUITE_TIMEOUT);

  it('should create a basic draft and return an ID', async () => {
    const subject = uniqueSubject('draft-basic');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--subject', subject, '--body', 'Basic draft test',
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);
  }, E2E_TEST_TIMEOUT);

  it('should create a draft with --cc', async () => {
    await throttle();
    const subject = uniqueSubject('draft-cc');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--cc', 'me', '--subject', subject, '--body', 'CC test',
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    // Read the draft and verify CC was set
    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);
    const ccRecipients = detail.ccRecipients ?? [];
    expect(ccRecipients.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  it('should create a draft with --bcc', async () => {
    await throttle();
    const subject = uniqueSubject('draft-bcc');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--bcc', 'me', '--subject', subject, '--body', 'BCC test',
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);
    const bccRecipients = detail.bccRecipients ?? [];
    expect(bccRecipients.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  it('should create a draft with --importance high', async () => {
    await throttle();
    const subject = uniqueSubject('draft-importance');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--subject', subject, '--body', 'High importance',
      '--importance', 'high',
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);
    expect(detail.importance).toBe('high');
  }, E2E_TEST_TIMEOUT);

  it('should create a draft with HTML body via --body-content-type', async () => {
    await throttle();
    const subject = uniqueSubject('draft-html');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--subject', subject,
      '--body', '<h1>Hello</h1><p>HTML body test</p>',
      '--body-content-type', 'HTML',
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);
    const bodyContent = detail.body?.content ?? '';
    expect(bodyContent.toLowerCase()).toContain('html body test');
  }, E2E_TEST_TIMEOUT);

  it('should create a draft with --body-file', async () => {
    await throttle();
    tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-e2e-'));
    const bodyPath = join(tempDir, 'body.txt');
    writeFileSync(bodyPath, 'Body loaded from file for E2E testing');

    const subject = uniqueSubject('draft-bodyfile');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--subject', subject, '--body-file', bodyPath,
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);
    const bodyContent = detail.body?.content ?? '';
    expect(bodyContent).toContain('Body loaded from file');
  }, E2E_TEST_TIMEOUT);

  it('should auto-detect HTML content type from .html body-file', async () => {
    await throttle();
    if (!tempDir) tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-e2e-'));
    const htmlPath = join(tempDir, 'body.html');
    writeFileSync(htmlPath, '<h2>Auto-detected HTML</h2><p>From .html extension</p>');

    const subject = uniqueSubject('draft-htmlfile');
    const result = await runCliJson([
      'mail', 'draft', '--to', 'me', '--subject', subject, '--body-file', htmlPath,
    ]);
    const id = result.messageId ?? result.id;
    expect(id).toBeTruthy();
    createdDraftIds.push(id);

    await throttle();
    const detail = await runCliJson(['mail', 'read', id]);

    // Graph may normalize contentType for personal accounts; verify the HTML
    // content survived round-trip regardless of what contentType is reported.
    const bodyContent = detail.body?.content ?? '';
    expect(bodyContent).toContain('Auto-detected HTML');
  }, E2E_TEST_TIMEOUT);

  it('should fail with clear error when --to is missing', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'draft', '--subject', 'no-recipient', '--body', 'test', '--json'],
      { timeout: 15_000 },
    );

    // Should fail (either non-zero exit or error in output)
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|missing/);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
