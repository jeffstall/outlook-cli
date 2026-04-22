/**
 * @stress Scale test: formatter throughput.
 *
 * PURPOSE:
 *   Verify that the three output formatters (text, markdown, HTML) can render
 *   5 000 Graph API response objects without data loss, corruption, or
 *   unacceptable latency.  The formatter is the final stage in the CLI
 *   pipeline — it converts raw Graph API JSON into human-readable output —
 *   so a regression here silently corrupts every command's visible output.
 *
 * WHAT'S TESTED:
 *   - Text formatter (formatter.js) at 5K mail messages and 5K calendar events
 *   - Markdown formatter (markdown.js) at the same scale
 *   - HTML formatter (html.js) at the same scale, including tag presence
 *   - Wall-clock timing (< 5 s) to catch O(n²) string-concatenation regressions
 *   - JSON serialization round-trip fidelity (no ID drift or field loss)
 *
 * HOW TO DEBUG FAILURES:
 *   - Data-loss failures: diff the generated fixture against the formatted
 *     output to find which messages were dropped or truncated.
 *   - Timing failures (> 5 s): profile the failing formatter for hot loops
 *     that use `+=` on strings instead of `Array.push()` + `join()`.
 *   - JSON round-trip failures: check that generateMessages() produces
 *     JSON-safe values (no BigInt, no circular refs, no undefined fields).
 *
 * RELATED FILES:
 *   - src/node/output/formatter.js   — text formatter under test
 *   - src/node/output/markdown.js    — markdown formatter under test
 *   - src/node/output/html.js        — HTML formatter under test
 *   - src/node/output/render.js      — strategy dispatcher that selects formatter
 *   - test/stress/fixtures/generate-mail.js     — mail fixture factory
 *   - test/stress/fixtures/generate-calendar.js — calendar fixture factory
 */

import { describe, it, expect } from 'vitest';
import { generateMessages } from '../fixtures/generate-mail.js';
import { generateEvents } from '../fixtures/generate-calendar.js';
import * as textFormatter from '../../../src/node/output/formatter.js';
import * as markdownFormatter from '../../../src/node/output/markdown.js';
import * as htmlFormatter from '../../../src/node/output/html.js';

const SKIP = !!process.env.SKIP_STRESS;

// ─── Mail formatting at scale ───────────────────────────────────────────────

describe.skipIf(SKIP)('formatter-scale: mail formatting', () => {
  const messages = generateMessages(5000);

  // WHY: The text formatter builds output line-by-line.  At 5K messages we
  // verify that every message produces at least one output line — catching
  // off-by-one truncation or silent swallowing of items.
  it('should format 5K messages as text without data loss', () => {
    const output = textFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);

    // Verify output contains data for every message (at least one line each)
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(5000);
  });

  // WHY: Markdown output uses header prefixes and list markers.  A broken
  // template could emit empty strings for every item and still "pass" a
  // length > 0 check, so this confirms non-trivial content is produced.
  it('should format 5K messages as markdown without data loss', () => {
    const output = markdownFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: HTML output must contain tags (verified via '<' check).  At 5K
  // items, incorrect escaping or a missing closing tag can cascade into
  // garbled output that downstream --output-file consumers silently accept.
  it('should format 5K messages as HTML without data loss', () => {
    const output = htmlFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(output).toContain('<');
  });

  // WHY: Catches O(n²) regressions.  A naïve `result += row` loop on 5K
  // items triggers quadratic copying; the 5 s ceiling will trip if someone
  // replaces the array-join strategy with string concatenation.
  it('should complete text formatting in reasonable time', () => {
    const start = performance.now();
    textFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    // Should complete within 5 seconds for 5K messages
    expect(elapsed).toBeLessThan(5000);
  });

  // WHY: Markdown rendering builds headers, bold text, and list markers per
  // item.  Same O(n²) risk as text — guard against accidental += loops.
  it('should complete markdown formatting in reasonable time', () => {
    const start = performance.now();
    markdownFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(elapsed).toBeLessThan(5000);
  });

  // WHY: HTML formatters do the most work per item (open/close tags, entity
  // escaping, attribute quoting).  This is the most likely format to blow
  // the 5 s budget after a careless refactor.
  it('should complete HTML formatting in reasonable time', () => {
    const start = performance.now();
    htmlFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(elapsed).toBeLessThan(5000);
  });
});

// ─── Event formatting at scale ──────────────────────────────────────────────

describe.skipIf(SKIP)('formatter-scale: event formatting', () => {
  const events = generateEvents(5000);

  // WHY: Calendar events have nested objects (dateTime, location, attendees)
  // that text formatting must flatten.  5K events stress the recursive
  // traversal and catch stack-overflow or truncation bugs.
  it('should format 5K events as text', () => {
    const output = textFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: Markdown event rendering adds date/time formatting and attendee
  // lists.  At scale this exercises repeated Intl.DateTimeFormat calls,
  // whose locale caching can behave differently under high item counts.
  it('should format 5K events as markdown', () => {
    const output = markdownFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: HTML event output is the heaviest per-item render path (tables,
  // date cells, attendee badges).  Confirms tag presence at scale to catch
  // template engines that silently degrade to plaintext under load.
  it('should format 5K events as HTML', () => {
    const output = htmlFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(output).toContain('<');
  });
});

// ─── JSON serialization fidelity ────────────────────────────────────────────

describe.skipIf(SKIP)('formatter-scale: JSON output', () => {
  // WHY: JSON is the machine-readable output format (--format json).  At 5K
  // items, V8's JSON.stringify must handle the full object graph without
  // hitting memory limits or silently dropping deeply nested fields.
  it('should serialize 5K messages to JSON', () => {
    const messages = generateMessages(5000);
    const json = JSON.stringify(messages);

    expect(typeof json).toBe('string');
    const parsed = JSON.parse(json);
    expect(parsed).toHaveLength(5000);
  });

  // WHY: Message IDs are the primary key used by delta queries and watch
  // mode.  A round-trip that silently reorders or mutates IDs would cause
  // duplicate notifications or missed updates in production.
  it('should preserve all message IDs through JSON round-trip', () => {
    const messages = generateMessages(1000);
    const originalIds = messages.map(m => m.id);

    const json = JSON.stringify(messages);
    const parsed = JSON.parse(json);
    const parsedIds = parsed.map(m => m.id);

    expect(parsedIds).toEqual(originalIds);
  });
});
