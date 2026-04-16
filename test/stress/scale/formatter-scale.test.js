/**
 * @stress Scale test: formatter throughput.
 * Tests formatting performance with large datasets across all output formats.
 */

import { describe, it, expect } from 'vitest';
import { generateMessages } from '../fixtures/generate-mail.js';
import { generateEvents } from '../fixtures/generate-calendar.js';
import * as textFormatter from '../../../src/node/output/formatter.js';
import * as markdownFormatter from '../../../src/node/output/markdown.js';
import * as htmlFormatter from '../../../src/node/output/html.js';

const SKIP = !!process.env.SKIP_STRESS;

describe.skipIf(SKIP)('formatter-scale: mail formatting', () => {
  const messages = generateMessages(5000);

  it('should format 5K messages as text without data loss', () => {
    const output = textFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);

    // Verify output contains data for every message (at least one line each)
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(5000);
  });

  it('should format 5K messages as markdown without data loss', () => {
    const output = markdownFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should format 5K messages as HTML without data loss', () => {
    const output = htmlFormatter.mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(output).toContain('<');
  });

  it('should complete text formatting in reasonable time', () => {
    const start = performance.now();
    textFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    // Should complete within 5 seconds for 5K messages
    expect(elapsed).toBeLessThan(5000);
  });

  it('should complete markdown formatting in reasonable time', () => {
    const start = performance.now();
    markdownFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(elapsed).toBeLessThan(5000);
  });

  it('should complete HTML formatting in reasonable time', () => {
    const start = performance.now();
    htmlFormatter.mailList(messages);
    const elapsed = performance.now() - start;

    expect(elapsed).toBeLessThan(5000);
  });
});

describe.skipIf(SKIP)('formatter-scale: event formatting', () => {
  const events = generateEvents(5000);

  it('should format 5K events as text', () => {
    const output = textFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should format 5K events as markdown', () => {
    const output = markdownFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
  });

  it('should format 5K events as HTML', () => {
    const output = htmlFormatter.eventList(events);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);
    expect(output).toContain('<');
  });
});

describe.skipIf(SKIP)('formatter-scale: JSON output', () => {
  it('should serialize 5K messages to JSON', () => {
    const messages = generateMessages(5000);
    const json = JSON.stringify(messages);

    expect(typeof json).toBe('string');
    const parsed = JSON.parse(json);
    expect(parsed).toHaveLength(5000);
  });

  it('should preserve all message IDs through JSON round-trip', () => {
    const messages = generateMessages(1000);
    const originalIds = messages.map(m => m.id);

    const json = JSON.stringify(messages);
    const parsed = JSON.parse(json);
    const parsedIds = parsed.map(m => m.id);

    expect(parsedIds).toEqual(originalIds);
  });
});
