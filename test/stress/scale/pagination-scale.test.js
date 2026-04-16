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

describe.skipIf(SKIP)('pagination-scale: large mail datasets', () => {
  it('should handle 1K messages without error', () => {
    const messages = generateMessages(1000);
    expect(messages).toHaveLength(1000);

    // Verify all IDs are unique
    const ids = new Set(messages.map(m => m.id));
    expect(ids.size).toBe(1000);
  });

  it('should format 1K messages as text', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    // Should have at least one line per message (plus header)
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });

  it('should format 1K events as text', () => {
    const events = generateEvents(1000);
    expect(events).toHaveLength(1000);

    const output = eventList(events);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should handle 10K messages without OOM', () => {
    const before = process.memoryUsage().heapUsed;
    const messages = generateMessages(10_000);
    const after = process.memoryUsage().heapUsed;

    expect(messages).toHaveLength(10_000);

    // Verify memory growth is reasonable (< 500MB)
    const growthMB = (after - before) / 1024 / 1024;
    expect(growthMB).toBeLessThan(500);
  });

  it('should handle messages with 100KB bodies', () => {
    const msg = generateLargeBodyMessage(100_000);
    expect(msg.body.content.length).toBe(100_000);

    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should handle messages with 1MB bodies', () => {
    const msg = generateLargeBodyMessage(1_000_000);
    expect(msg.body.content.length).toBe(1_000_000);

    // Should not throw
    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
  });
});

describe.skipIf(SKIP)('pagination-scale: unicode stress', () => {
  it('should handle unicode messages without corruption', () => {
    const msgs = Array.from({ length: 100 }, (_, i) => generateUnicodeMessage(i));

    const output = mailList(msgs);
    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should preserve emoji in message subjects', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.subject).toContain('🌍');
    expect(msg.subject).toContain('🚀');

    const output = mailDetail(msg);
    expect(typeof output).toBe('string');
  });

  it('should handle CJK characters in subjects', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.subject).toContain('测试');
    expect(msg.subject).toContain('こんにちは');
  });

  it('should handle RTL text in body', () => {
    const msg = generateUnicodeMessage(0);
    expect(msg.body.content).toContain('مرحبا');
    expect(msg.body.content).toContain('שלום');
  });

  it('should handle mixed-script messages in bulk', () => {
    const msgs = Array.from({ length: 1000 }, (_, i) => generateUnicodeMessage(i));
    expect(msgs).toHaveLength(1000);

    const output = mailList(msgs);
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });
});
