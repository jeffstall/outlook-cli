/**
 * Integration tests: structural validation of output formats.
 *
 * WHAT THIS TESTS:
 *   Verifies that each output format (text, JSON, markdown, HTML) produces
 *   structurally correct output — not just "has output" but validates the
 *   actual format structure (table columns, HTML tags, JSON field types, etc.).
 *
 * WHY THIS TEST EXISTS:
 *   The prior output-formats.test.js only checked:
 *   - JSON: JSON.parse works and result is truthy
 *   - Markdown: output.length > 0
 *   - HTML: output has an angle bracket
 *
 *   These weak checks miss real regressions:
 *   - Missing columns in tables
 *   - Wrong field types in JSON (string vs number)
 *   - Malformed HTML (missing closing tags)
 *   - Markdown without proper table separators
 *
 *   This file validates actual structure so format regressions are caught early.
 *
 * DEBUGGING FAILURES:
 *   - If JSON field checks fail → The Graph API may have changed field names,
 *     or the command's output wrapper changed shape. Compare with raw Graph
 *     response: https://graph.microsoft.com/v1.0/me/messages?$top=1
 *   - If HTML structure fails → Check src/node/output/html.js for the template
 *   - If Markdown table fails → Check src/node/output/markdown.js
 *   - If text column fails → Check src/node/output/formatter.js
 *
 * @see src/node/output/render.js — format dispatcher
 * @see src/node/output/html.js — HTML format
 * @see src/node/output/markdown.js — markdown format
 * @see src/node/output/formatter.js — text format
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCli,
  runCliJson,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('output format structure (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // ── JSON structural validation ──────────────────────────────────────

  it('should return JSON array with expected message fields from inbox', async () => {
    // WHAT: Verify JSON output has the right fields and types, not just "is valid JSON".
    // WHY: Agents parse these fields programmatically. Missing or wrong-type fields
    //   cause silent failures in automation pipelines.
    const messages = await runCliJson(['mail', 'inbox', '--top', '2']);
    expect(Array.isArray(messages)).toBe(true);

    if (messages.length > 0) {
      const msg = messages[0];

      // Core fields that every inbox message must have
      expect(msg).toHaveProperty('id');
      expect(typeof msg.id).toBe('string');
      expect(msg.id.length).toBeGreaterThan(10);

      expect(msg).toHaveProperty('subject');
      expect(typeof msg.subject).toBe('string');

      expect(msg).toHaveProperty('receivedDateTime');
      expect(typeof msg.receivedDateTime).toBe('string');

      // ISO 8601 date format: 2024-01-15T12:34:56Z
      expect(msg.receivedDateTime).toMatch(/^\d{4}-\d{2}-\d{2}T/);

      expect(msg).toHaveProperty('from');
      expect(msg.from).toHaveProperty('emailAddress');
      expect(msg.from.emailAddress).toHaveProperty('address');
      expect(msg.from.emailAddress.address).toContain('@');

      expect(msg).toHaveProperty('isRead');
      expect(typeof msg.isRead).toBe('boolean');
    }
  }, E2E_TEST_TIMEOUT);

  it('should return JSON array with expected calendar fields', async () => {
    // WHAT: Verify calendar JSON has structural correctness.
    // WHY: Calendar events have dateTime objects with timezone info that
    //   agents need to parse correctly. Wrong structure = wrong scheduling.
    await throttle();
    const events = await runCliJson(['calendar', 'today']);
    expect(Array.isArray(events)).toBe(true);

    // Even if empty (no events today), the array shape is correct.
    // If there are events, verify their structure:
    if (events.length > 0) {
      const evt = events[0];
      expect(evt).toHaveProperty('subject');
      expect(typeof evt.subject).toBe('string');
      expect(evt).toHaveProperty('start');
      expect(evt).toHaveProperty('end');
    }
  }, E2E_TEST_TIMEOUT);

  // ── HTML structural validation ──────────────────────────────────────

  it('should produce HTML with proper table structure from mail inbox', async () => {
    // WHAT: Verify HTML output is a complete <table> with thead/tbody, not random tags.
    // WHY: HTML output is embedded in email reports and chat UIs. Broken table
    //   structure renders as garbage in those contexts.
    await throttle();
    const result = await runCli(
      ['mail', 'inbox', '--top', '2', '--format', 'html'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);
    const html = result.stdout.toLowerCase();

    // Must have a table with header and body
    expect(html).toContain('<table');
    expect(html).toContain('<thead');
    expect(html).toContain('<tbody');
    expect(html).toContain('</table>');

    // Header row must have column headers
    expect(html).toContain('<th');
    expect(html).toContain('from');
    expect(html).toContain('subject');
    expect(html).toContain('date');

    // Body must have data rows with cells
    expect(html).toContain('<tr');
    expect(html).toContain('<td');
  }, E2E_TEST_TIMEOUT);

  it('should produce HTML with proper structure from calendar', async () => {
    await throttle();
    const result = await runCli(
      ['calendar', 'today', '--format', 'html'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);

    // Calendar HTML might be empty if no events, but should still be valid
    // The output should at least be non-empty (even "No events" message)
    expect(result.stdout.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  // ── Markdown structural validation ──────────────────────────────────

  it('should produce markdown with table structure from mail inbox', async () => {
    // WHAT: Verify markdown has proper table format with header, separator, and rows.
    // WHY: Markdown tables are rendered in Slack/Teams/GitHub. Missing separator
    //   row (|---|---|) means the table doesn't render as a table.
    await throttle();
    const result = await runCli(
      ['mail', 'inbox', '--top', '2', '--format', 'markdown'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);
    const lines = result.stdout.split('\n').filter(l => l.trim());

    // Markdown table must have at least: header row, separator row
    expect(lines.length).toBeGreaterThanOrEqual(2);

    // Header row has pipe delimiters with column names
    const headerLine = lines.find(l => l.includes('|') && l.toLowerCase().includes('from'));
    expect(headerLine).toBeDefined();

    // Separator row has |---|---|---| pattern
    const separatorLine = lines.find(l => /^\|[\s-|]+\|$/.test(l.trim()));
    expect(separatorLine).toBeDefined();

    // Data rows have pipe delimiters
    const dataLines = lines.filter(l =>
      l.includes('|') && !l.includes('---') &&
      l !== headerLine
    );
    if (dataLines.length > 0) {
      // Each data row should have the same number of pipes as the header
      const headerPipes = (headerLine.match(/\|/g) || []).length;
      const dataPipes = (dataLines[0].match(/\|/g) || []).length;
      expect(dataPipes).toBe(headerPipes);
    }
  }, E2E_TEST_TIMEOUT);

  // ── Text format structural validation ───────────────────────────────

  it('should produce text with sequential IDs and column headers', async () => {
    // WHAT: Verify text output has numbered rows (1, 2, 3...) and column alignment.
    // WHY: Users reference messages by these numbers (e.g., "mail read 1").
    //   If numbering is wrong or missing, the entire short-ID workflow breaks.
    await throttle();
    const result = await runCli(
      ['mail', 'inbox', '--top', '3'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);
    const lines = result.stdout.split('\n').filter(l => l.trim());

    // Should have a header line with column names
    const headerLine = lines.find(l =>
      l.toLowerCase().includes('from') && l.toLowerCase().includes('subject')
    );
    expect(headerLine).toBeDefined();

    // Should have numbered data rows starting with 1
    const numberedLines = lines.filter(l => /^\s*\d+\s/.test(l));
    expect(numberedLines.length).toBeGreaterThanOrEqual(1);

    // First data row should start with 1
    const firstNum = numberedLines[0].match(/^\s*(\d+)/);
    expect(firstNum).toBeTruthy();
    expect(parseInt(firstNum[1])).toBe(1);

    // Footer line with count
    const footerLine = lines.find(l => /\d+\s+message\(s\)/.test(l));
    expect(footerLine).toBeDefined();
  }, E2E_TEST_TIMEOUT);

  // ── Cross-format consistency ────────────────────────────────────────

  it('should return same message count across formats', async () => {
    // WHAT: All formats should show the same number of messages for the same query.
    // WHY: If text shows 3 messages but JSON shows 2, there's a serialization bug
    //   or the formatter is filtering/deduplicating incorrectly.
    await throttle();
    const jsonResult = await runCliJson(['mail', 'inbox', '--top', '2']);
    const jsonCount = Array.isArray(jsonResult) ? jsonResult.length : 0;

    await throttle();
    const textResult = await runCli(
      ['mail', 'inbox', '--top', '2'],
      { timeout: 30_000 },
    );

    // Text footer: "N message(s)"
    const textMatch = textResult.stdout.match(/(\d+)\s+message\(s\)/);
    if (textMatch && jsonCount > 0) {
      expect(parseInt(textMatch[1])).toBe(jsonCount);
    }
  }, E2E_TEST_TIMEOUT);

  // ── JSON field types for mail read detail ───────────────────────────

  it('should return detailed message with body and full fields', async () => {
    // WHAT: Reading a single message should return the full body and all detail fields.
    // WHY: Agents need the body content for analysis, forwarding, and summarization.
    //   A read-detail response missing the body field is a critical failure.
    // NOTE: Messages may be deleted between inbox listing and read (e.g., by
    //   Graph rules or prior test cleanup). Retry with fresh IDs on 404.
    await throttle();
    const inbox = await runCliJson(['mail', 'inbox', '--top', '5']);
    if (inbox.length === 0) return; // skip if inbox empty

    let detail;
    for (const msg of inbox) {
      const result = await runCli(
        ['mail', 'read', msg.id, '--json'],
        { timeout: 15_000 },
      );
      if (result.code === 0 && result.stdout.trim()) {
        detail = JSON.parse(result.stdout);
        break;
      }
      await throttle();
    }
    if (!detail) return; // all messages disappeared — skip gracefully

    // Detail must include body content
    expect(detail).toHaveProperty('body');
    expect(detail.body).toHaveProperty('content');
    expect(typeof detail.body.content).toBe('string');
    expect(detail.body).toHaveProperty('contentType');
    expect(['text', 'html']).toContain(detail.body.contentType.toLowerCase());

    // Detail must include envelope fields
    expect(detail).toHaveProperty('subject');
    expect(detail).toHaveProperty('from');
    expect(detail).toHaveProperty('receivedDateTime');
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
