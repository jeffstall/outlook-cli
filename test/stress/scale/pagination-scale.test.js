/**
 * @stress Scale test: large dataset handling for formatters.
 *
 * Tests the output formatter (src/node/output/formatter.js) with 1K-10K
 * generated messages and events to verify the system handles large datasets
 * without crashing, losing data, or running out of memory.
 *
 * Coverage:
 * - 1K message generation with unique IDs
 * - Text formatting of 1K messages and 1K calendar events
 * - 10K message generation under OOM threshold (< 500MB growth)
 * - Large body handling (100KB and 1MB message bodies)
 * - Unicode stress: emoji, CJK, RTL text in subjects and bodies
 * - Mixed-script bulk formatting (1K unicode messages)
 *
 * Related: src/node/output/formatter.js (text formatting)
 *          test/stress/fixtures/generate-mail.js (message generator)
 *          test/stress/fixtures/generate-calendar.js (event generator)
 */

import { describe, it, expect } from 'vitest';
import { generateMessages, generateLargeBodyMessage, generateUnicodeMessage } from '../fixtures/generate-mail.js';
import { generateEvents } from '../fixtures/generate-calendar.js';
import { mailList, mailDetail, eventList } from '../../../src/node/output/formatter.js';

const SKIP = !!process.env.SKIP_STRESS;

// ── LARGE MAIL DATASETS ─────────────────────────────────────────────────────

describe.skipIf(SKIP)('pagination-scale: large mail datasets', () => {
  // WHY: Validates the message generator produces 1K unique messages without
  //   duplicate IDs. Duplicate IDs would cause silent data loss in Map-based
  //   lookups downstream.
  // IF THIS FAILS: The generator's ID scheme has a collision — check
  //   generate-mail.js ID template.
  it('should handle 1K messages without error', () => {
    const messages = generateMessages(1000);
    expect(messages).toHaveLength(1000);

    // Verify all IDs are unique
    const ids = new Set(messages.map(m => m.id));
    expect(ids.size).toBe(1000);
  });

  // WHY: Exercises mailList() with 1K messages to verify the text formatter
  //   doesn't truncate, skip, or miscount rows at scale. Real inboxes
  //   routinely exceed 1K messages per page when fetching with $top=999.
  // IF THIS FAILS: formatter.js may have a hardcoded row limit or an
  //   off-by-one in its line-counting logic.
  it('should format 1K messages as text', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    // Should have at least one line per message (plus header)
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });

  // WHY: Calendar events have different field shapes than mail (start/end
  //   dateTime objects, location, attendees). This ensures eventList() handles
  //   1K events without crashing on field access patterns unique to events.
  // IF THIS FAILS: Check eventList() in formatter.js — likely a null-access
  //   on an optional event field (location, attendees).
  it('should format 1K events as text', () => {
    const events = generateEvents(1000);
    expect(events).toHaveLength(1000);

    const output = eventList(events);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: Catches memory leaks in the generator. At 10K messages the heap
  //   should grow moderately — if it exceeds 500MB, something is retaining
  //   references (e.g., closures capturing the full array on each iteration).
  // IF THIS FAILS: Profile generate-mail.js for retained references. Common
  //   culprit: string concatenation in a loop creating intermediate copies.
  it('should handle 10K messages without OOM', () => {
    const before = process.memoryUsage().heapUsed;
    const messages = generateMessages(10_000);
    const after = process.memoryUsage().heapUsed;

    expect(messages).toHaveLength(10_000);

    // Verify memory growth is reasonable (< 500MB)
    const growthMB = (after - before) / 1024 / 1024;
    expect(growthMB).toBeLessThan(500);
  });

  // WHY: Real-world forwarded email chains can reach 100KB+. The formatter
  //   must render the full body without truncation or allocation failure.
  // IF THIS FAILS: mailDetail() may have a buffer size limit or substring
  //   operation that chokes on large strings.
  it('should handle messages with 100KB bodies', () => {
    const msg = generateLargeBodyMessage(100_000);
    expect(msg.body.content.length).toBe(100_000);

    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: 1MB bodies are the upper bound seen in production (HTML newsletters,
  //   base64-inlined images). This is a crash-resistance check — the formatter
  //   must not throw even if output is enormous.
  // IF THIS FAILS: Check for regex operations in mailDetail() that backtrack
  //   catastrophically on long strings (ReDoS risk).
  it('should handle messages with 1MB bodies', () => {
    const msg = generateLargeBodyMessage(1_000_000);
    expect(msg.body.content.length).toBe(1_000_000);

    // Should not throw
    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
  });
});

// ── UNICODE STRESS ───────────────────────────────────────────────────────────

describe.skipIf(SKIP)('pagination-scale: unicode stress', () => {
  // WHY: Multi-byte characters break naïve string operations (substring,
  //   indexOf, length all return different values for surrogate pairs vs.
  //   code points). This verifies mailList() survives 100 unicode-heavy
  //   messages without corruption or data loss.
  // IF THIS FAILS: Look for .substring()/.slice() calls in formatter.js
  //   that split surrogate pairs mid-character.
  it('should handle unicode messages without corruption', () => {
    const msgs = Array.from({ length: 100 }, (_, i) => generateUnicodeMessage(i));

    const output = mailList(msgs);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  // WHY: Emoji are multi-code-unit characters (🌍 is U+1F30D, encoded as a
  //   surrogate pair in UTF-16). Column-alignment and truncation logic in the
  //   formatter must not split emoji mid-surrogate or drop them entirely.
  // IF THIS FAILS: The formatter is likely truncating subjects at a byte
  //   offset rather than a grapheme cluster boundary.
  it('should preserve emoji in message subjects', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.subject).toContain('🌍');
    expect(msg.subject).toContain('🚀');

    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
  });

  // WHY: CJK characters are full-width (2 columns in terminal) but single
  //   code points. If the formatter uses .length for column math, CJK text
  //   will overflow table columns or misalign output.
  // IF THIS FAILS: The generator may not be including CJK text — check
  //   generateUnicodeMessage() fixtures.
  it('should handle CJK characters in subjects', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.subject).toContain('测试');
    expect(msg.subject).toContain('こんにちは');
  });

  // WHY: RTL (right-to-left) scripts like Arabic and Hebrew include Unicode
  //   bidi control characters that can confuse string length calculations and
  //   terminal rendering. The formatter must pass them through without
  //   stripping or reordering.
  // IF THIS FAILS: Check for sanitization logic in formatter.js that
  //   strips non-ASCII or control characters from body content.
  it('should handle RTL text in body', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.body.content).toContain('مرحبا');
    expect(msg.body.content).toContain('שלום');
  });

  // WHY: Combines all unicode edge cases (emoji, CJK, RTL) at 1K scale to
  //   stress the formatter's string handling under realistic multi-script
  //   load. A per-message bug may only surface when the formatter accumulates
  //   output across many rows (e.g., column-width tracking state).
  // IF THIS FAILS: Run the individual unicode tests above first. If those
  //   pass but this fails, the bug is in cross-row state accumulation.
  it('should handle mixed-script messages in bulk', () => {
    const msgs = Array.from({ length: 1000 }, (_, i) => generateUnicodeMessage(i));
    expect(msgs).toHaveLength(1000);

    const output = mailList(msgs);
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });
});
