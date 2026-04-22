/**
 * @file formatter.test.js — Plain-text output formatter tests
 *
 * PURPOSE: Verifies the default (non-Markdown, non-HTML) text output path that
 *          renders CLI results to the terminal. This is the format users see
 *          unless they pass `--format markdown`, `--format html`, or `--json`.
 *
 * WHAT IS TESTED:
 *   - `formatOutput()` — JSON serialisation mode (`--json` flag). Ensures
 *     objects, nulls, and empty arrays all round-trip through console.log
 *     correctly so that piped-to-jq workflows don't break.
 *   - `attachmentList()` — Standalone attachment table rendering with
 *     human-readable sizes (KB/MB), MIME types, inline markers, and
 *     graceful handling of missing or empty data.
 *   - `mailDetail()` — Full single-message detail view, specifically the
 *     attachment section that embeds attachmentList output with 📎 icons.
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/output/formatter.test.js
 *   — Tests intercept console.log; if one fails, check whether formatter.js
 *     changed its console output contract (e.g. switched to process.stdout).
 *
 * RELATED FILES:
 *   src/node/output/formatter.js  — Implementation under test
 *   src/node/output/render.js     — Dispatcher that selects formatter vs
 *                                   markdown vs html based on --format flag
 *   test/unit/output/markdown.test.js — Parallel tests for Markdown output
 */
import { describe, it, expect } from 'vitest';
import { formatOutput, attachmentList, mailDetail } from '../../../src/node/output/formatter.js';

// ── formatOutput — JSON serialisation mode ─────────────────────────────────
describe('Output Formatter', () => {
  // WHY: The --json flag causes formatOutput to JSON.stringify the data and
  // write it to console.log. Scripts and CI pipelines pipe this to jq, so
  // the output must be valid JSON with all original keys preserved.
  it('should format JSON output to stdout', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    const data = { id: '123', name: 'Test' };
    formatOutput(data, { json: true });

    console.log = originalLog;

    const output = JSON.parse(logs[0]);
    expect(output.id).toBe('123');
    expect(output.name).toBe('Test');
  });

  // WHY: `null` is a valid JSON value. If formatOutput coerces it to an empty
  // string or skips output entirely, downstream consumers (jq, scripts) break
  // because they expect parseable JSON on stdout for every invocation.
  it('should handle null data in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput(null, { json: true });

    console.log = originalLog;
    expect(logs[0]).toBe('null');
  });

  // WHY: "No results" queries return []. The JSON output must be a valid empty
  // array — not an empty string or "undefined" — so callers can rely on
  // `| jq length` returning 0 instead of a parse error.
  it('should handle empty arrays in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput([], { json: true });

    console.log = originalLog;
    expect(JSON.parse(logs[0])).toEqual([]);
  });
});

// ── attachmentList — standalone attachment table rendering ──────────────────
describe('attachmentList', () => {
  // WHY: This is the happy-path smoke test. It verifies that every column in
  // the attachment table (name, human-readable size, MIME type, inline flag)
  // is present, and that the summary footer ("2 attachment(s)") is appended.
  // Size conversion (102400 → "100.0 KB") is especially fragile — a
  // denominator change (1000 vs 1024) silently corrupts the display.
  it('should format attachment table with name, size, type, and inline status', () => {
    const attachments = [
      { name: 'report.pdf', size: 102400, contentType: 'application/pdf', isInline: false },
      { name: 'logo.png', size: 5120, contentType: 'image/png', isInline: true },
    ];
    const result = attachmentList(attachments);

    expect(result).toContain('report.pdf');
    expect(result).toContain('100.0 KB');
    expect(result).toContain('application/pdf');
    expect(result).toContain('logo.png');
    expect(result).toContain('5.0 KB');
    expect(result).toContain('2 attachment(s)');
  });

  // WHY: An empty attachment array is a normal API response (hasAttachments
  // can be false). The function must return a user-friendly sentinel string,
  // not an empty table or a thrown error.
  it('should return "No attachments found." for empty array', () => {
    expect(attachmentList([])).toBe('No attachments found.');
  });

  // WHY: Graph API may omit the attachments array entirely (null) rather than
  // returning []. Both null and undefined must produce the same sentinel
  // string — a TypeError here would crash the CLI mid-render.
  it('should return "No attachments found." for null/undefined', () => {
    expect(attachmentList(null)).toBe('No attachments found.');
    expect(attachmentList(undefined)).toBe('No attachments found.');
  });

  // WHY: Graph API attachment objects may lack `name`, `size`, or
  // `contentType` fields (e.g. reference attachments). The formatter must
  // fill defaults ("unnamed", "0 B") instead of rendering "undefined".
  it('should handle attachments with missing fields', () => {
    const attachments = [{ id: 'att1' }];
    const result = attachmentList(attachments);
    expect(result).toContain('unnamed');
    expect(result).toContain('0 B');
  });
});

// ── mailDetail — single-message view with embedded attachment section ───────
describe('mailDetail with attachments', () => {
  // WHY: When `mail read` fetches a message with `--attachments`, the Graph
  // response includes an `attachmentList` array. mailDetail must render each
  // attachment with a 📎 prefix, human-readable size, and an "[inline]"
  // marker for embedded images — this is the primary visual cue users rely on
  // to distinguish downloadable files from CID-referenced images.
  it('should show attachment details when attachmentList is present', () => {
    const message = {
      from: { emailAddress: { name: 'Test', address: 'test@example.com' } },
      subject: 'With attachments',
      receivedDateTime: '2025-07-10T12:00:00Z',
      isRead: true,
      hasAttachments: true,
      id: 'msg-123',
      body: { contentType: 'Text', content: 'Hello world' },
      attachmentList: [
        { name: 'file.pdf', size: 204800, isInline: false },
        { name: 'image.jpg', size: 1024, isInline: true },
      ],
    };
    const result = mailDetail(message);

    expect(result).toContain('📎 file.pdf');
    expect(result).toContain('200.0 KB');
    expect(result).toContain('📎 image.jpg');
    expect(result).toContain('[inline]');
  });

  // WHY: Most messages have no attachments, so `attachmentList` is absent from
  // the Graph response object. mailDetail must degrade to showing
  // "No attachments" without 📎 icons and must never throw a TypeError on
  // the missing property.
  it('should not crash when message has no attachmentList', () => {
    const message = {
      from: { emailAddress: { name: 'Test', address: 'test@example.com' } },
      subject: 'No attachments',
      receivedDateTime: '2025-07-10T12:00:00Z',
      isRead: true,
      hasAttachments: false,
      id: 'msg-456',
      body: { contentType: 'Text', content: 'Plain message' },
    };
    const result = mailDetail(message);
    expect(result).toContain('No attachments');
    expect(result).not.toContain('📎');
  });
});
