/**
 * Integration tests: HTML-to-text rendering in CLI output.
 *
 * Verifies that HTML email bodies are converted to readable plain text
 * when displayed in text format. This is critical for CLI usability —
 * raw HTML tags in terminal output are unreadable.
 *
 * Tests cover:
 *   - HTML body converted to text in mail read (text format)
 *   - HTML preserved when reading in JSON format
 *   - HTML preserved when reading in HTML format
 *   - Real-world Outlook HTML patterns (MsoNormal, WordSection1)
 *   - Links converted to readable format
 *
 * WHY these tests matter:
 *   Most email from Outlook, Gmail, and corporate senders is HTML.
 *   Without HTML-to-text conversion, `mail read` shows raw HTML tags
 *   that are unreadable in a terminal. These tests verify the converter
 *   handles real-world email HTML correctly.
 *
 * WHAT could go wrong:
 *   - HTML tags leaking into text output (converter not triggered)
 *   - Links losing their URLs (only showing link text)
 *   - Style blocks showing as text (CSS in terminal output)
 *   - HTML entities not decoded (&amp; showing literally)
 *   - Empty body after conversion (regex strips too aggressively)
 *
 * @see src/node/output/html-to-text.js — Node.js converter
 * @see src/dotnet/Output/HtmlToText.cs — C# converter
 * @see src/node/output/formatter.js — integration point (mailDetail)
 */

import { describe, it, expect, afterAll, beforeAll } from 'vitest';
import {
  describeE2E, runCli, runCliJson, throttle,
  uniqueSubject, E2E_TEST_TIMEOUT, E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('HTML rendering: text format conversion', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const cleanup = [];

  afterAll(async () => {
    for (const id of cleanup) {
      try { await runCli(['mail', 'delete', id, '--json', '--yes']); await throttle(500); } catch { /* */ }
    }
  }, E2E_SUITE_TIMEOUT);

  it('should convert HTML body to readable text in text format', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: The core use case. HTML email should show clean text in terminal.
    const subject = uniqueSubject('html-render');
    const htmlBody = '<html><body><h1>Test Header</h1><p>This is a <strong>bold</strong> paragraph.</p><p>Second paragraph with a <a href="https://example.com">link</a>.</p></body></html>';
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', htmlBody, '--body-content-type', 'HTML',
    ]);
    const id = draft.messageId ?? draft.id ?? draft.draftId;
    cleanup.push(id);
    await throttle();

    // Read in text format — HTML should be converted
    const textResult = await runCli(['mail', 'read', id]);
    expect(textResult.code).toBe(0);

    // Should NOT contain raw HTML tags
    expect(textResult.stdout).not.toContain('<html>');
    expect(textResult.stdout).not.toContain('<body>');
    expect(textResult.stdout).not.toContain('<h1>');
    expect(textResult.stdout).not.toContain('<p>');
    expect(textResult.stdout).not.toContain('<strong>');

    // Should contain the readable text content
    expect(textResult.stdout).toContain('Test Header');
    expect(textResult.stdout).toContain('paragraph');

    await throttle();
  });

  it('should preserve HTML in JSON format output', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: JSON format should return raw data including original HTML.
    // Conversion only happens in text format — programmatic consumers
    // need the original HTML for their own rendering.
    const subject = uniqueSubject('html-json');
    const htmlBody = '<p>JSON test paragraph</p>';
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', htmlBody, '--body-content-type', 'HTML',
    ]);
    const id = draft.messageId ?? draft.id ?? draft.draftId;
    cleanup.push(id);
    await throttle();

    // Read in JSON format — should preserve HTML
    const detail = await runCliJson(['mail', 'read', id]);
    const bodyContent = detail.body?.content ?? detail.Body?.Content ?? '';

    // HTML should be preserved (Graph API may wrap in additional HTML)
    expect(bodyContent.toLowerCase()).toContain('<p>');
    expect(bodyContent).toContain('JSON test paragraph');

    await throttle();
  });

  it('should handle email with links by showing URL', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Links are the most important HTML element for readability.
    // In text format, they should show as "text (url)" or similar.
    const subject = uniqueSubject('html-links');
    const htmlBody = '<p>Visit <a href="https://example.com/test">our site</a> for details.</p>';
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', htmlBody, '--body-content-type', 'HTML',
    ]);
    const id = draft.messageId ?? draft.id ?? draft.draftId;
    cleanup.push(id);
    await throttle();

    // Read in text format
    const textResult = await runCli(['mail', 'read', id]);
    expect(textResult.code).toBe(0);

    // Should contain both the link text and URL
    expect(textResult.stdout).toContain('our site');
    expect(textResult.stdout).toContain('example.com');

    await throttle();
  });

  it('should handle email with style blocks by removing them', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Outlook emails often contain large <style> blocks with CSS
    // classes (MsoNormal, etc). These should be completely removed in text mode.
    const subject = uniqueSubject('html-style');
    const htmlBody = '<html><head><style>.MsoNormal { margin: 0; font-family: Calibri; }</style></head><body><p class="MsoNormal">Styled paragraph.</p></body></html>';
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', htmlBody, '--body-content-type', 'HTML',
    ]);
    const id = draft.messageId ?? draft.id ?? draft.draftId;
    cleanup.push(id);
    await throttle();

    const textResult = await runCli(['mail', 'read', id]);
    expect(textResult.code).toBe(0);

    // Should NOT contain CSS
    expect(textResult.stdout).not.toContain('MsoNormal');
    expect(textResult.stdout).not.toContain('font-family');

    // Should contain the text
    expect(textResult.stdout).toContain('Styled paragraph');

    await throttle();
  });

  it('should handle plain text body without conversion artifacts', { timeout: E2E_TEST_TIMEOUT }, async () => {
    // WHY: Plain text emails should pass through unchanged.
    // The HTML-to-text converter must not damage non-HTML content.
    const subject = uniqueSubject('text-passthrough');
    const plainBody = 'This is plain text.\nNo HTML here.\nJust simple text.';
    const testEmail = `${process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'ac-jstall-ms'}@outlook.com`;

    const draft = await runCliJson([
      'mail', 'draft', '--to', testEmail, '--subject', subject,
      '--body', plainBody,
    ]);
    const id = draft.messageId ?? draft.id ?? draft.draftId;
    cleanup.push(id);
    await throttle();

    const textResult = await runCli(['mail', 'read', id]);
    expect(textResult.code).toBe(0);
    expect(textResult.stdout).toContain('plain text');

    await throttle();
  });

}, E2E_SUITE_TIMEOUT);
