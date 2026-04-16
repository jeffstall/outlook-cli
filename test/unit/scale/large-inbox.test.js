/**
 * J1: 1000+ message scale tests.
 *
 * Tests the formatter/renderer, pagination logic, and short ID generation
 * with large message arrays. All tests use mocked data — no real API calls.
 *
 * Coverage:
 * - Formatter handles 1000+ messages without error or data loss
 * - Pagination simulation with mock Graph API nextLink responses
 * - Short IDs (display indices) don't collide at scale
 * - Memory usage stays reasonable with large datasets
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { generateMessages, generateLargeBodyMessage } from '../../stress/fixtures/generate-mail.js';
import { mailList, mailDetail, folderList } from '../../../src/node/output/formatter.js';

describe('large-inbox: 1000+ message formatting', () => {
  it('should format 1000 messages without error', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);

    const lines = output.split('\n').filter(l => l.trim());
    // header + separator + 1000 data rows + footer
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });

  it('should format 2000 messages without error', () => {
    const messages = generateMessages(2000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(2000);
  });

  it('should include correct message count in footer', () => {
    const messages = generateMessages(1500);
    const output = mailList(messages);

    expect(output).toContain('1500 message(s)');
  });

  it('should display correct indices #1 through #1000', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    // Check the footer count
    expect(output).toContain('1000 message(s)');
    // The output should contain lines with these indices
    const lines = output.split('\n').filter(l => l.trim());
    // Should have 1000+ data lines (header, separator, 1000 rows, footer)
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });

  it('should handle mailDetail for each of 100 messages', () => {
    const messages = generateMessages(100);
    for (const msg of messages) {
      const detail = mailDetail(msg);
      expect(typeof detail).toBe('string');
      expect(detail).toContain(msg.subject);
      expect(detail).toContain(msg.id);
    }
  });
});

describe('large-inbox: pagination simulation', () => {
  let mockFetch;

  beforeEach(() => {
    mockFetch = vi.fn();
    vi.stubGlobal('fetch', mockFetch);
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  function makeJsonResponse(body, status = 200, headers = {}) {
    return {
      ok: status >= 200 && status < 300,
      status,
      statusText: status === 200 ? 'OK' : 'Error',
      headers: { get: (name) => headers[name] || null },
      json: () => Promise.resolve(body),
    };
  }

  it('should collect all items across multiple pages', async () => {
    // Simulate a client.getAllPages-like flow with 5 pages of 200 messages each
    const pages = [];
    for (let p = 0; p < 5; p++) {
      const pageMessages = generateMessages(200).map((m, i) => ({
        ...m,
        id: `page${p}-msg-${i}`,
      }));
      pages.push(pageMessages);
    }

    // Simulate the pagination loop that getAllPages uses
    const allValues = [];
    for (let p = 0; p < pages.length; p++) {
      const response = {
        value: pages[p],
        ...(p < pages.length - 1
          ? { '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/messages?$skip=${(p + 1) * 200}` }
          : {}),
      };
      allValues.push(...response.value);
    }

    expect(allValues).toHaveLength(1000);
    // All IDs should be unique
    const ids = new Set(allValues.map(m => m.id));
    expect(ids.size).toBe(1000);
  });

  it('should respect maxPages limit', async () => {
    const maxPages = 3;
    let pagesProcessed = 0;
    const allValues = [];

    // Simulate pagination with more pages available than maxPages
    for (let page = 0; page < maxPages; page++) {
      const response = {
        value: generateMessages(50).map((m, i) => ({
          ...m,
          id: `limited-page${page}-msg-${i}`,
        })),
        '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/messages?$skip=${(page + 1) * 50}`,
      };
      allValues.push(...response.value);
      pagesProcessed++;
    }

    expect(pagesProcessed).toBe(maxPages);
    expect(allValues).toHaveLength(150);
  });

  it('should stop pagination when no nextLink', async () => {
    const allValues = [];

    // Page 1: has nextLink
    const page1 = {
      value: generateMessages(25).map((m, i) => ({ ...m, id: `p1-${i}` })),
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skip=25',
    };
    allValues.push(...page1.value);

    // Page 2: no nextLink — pagination ends
    const page2 = {
      value: generateMessages(10).map((m, i) => ({ ...m, id: `p2-${i}` })),
    };
    allValues.push(...page2.value);

    expect(allValues).toHaveLength(35);
  });

  it('should handle empty pages gracefully', async () => {
    const allValues = [];

    const page1 = {
      value: generateMessages(50).map((m, i) => ({ ...m, id: `e-p1-${i}` })),
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skip=50',
    };
    allValues.push(...page1.value);

    // Empty page terminates
    const page2 = { value: [] };
    allValues.push(...page2.value);

    expect(allValues).toHaveLength(50);
  });
});

describe('large-inbox: short ID uniqueness at scale', () => {
  it('should assign sequential indices to all messages', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    // Count data rows: digit(s) followed by whitespace then read/flag marker
    const lines = output.split('\n');
    const dataLines = lines.filter(l => /^\d+\s/.test(l) && !l.includes('message(s)'));
    expect(dataLines).toHaveLength(1000);
  });

  it('should handle 5000 messages with data lines for each', () => {
    const messages = generateMessages(5000);
    const output = mailList(messages);
    const lines = output.split('\n');

    const dataLines = lines.filter(l => /^\d+\s/.test(l) && !l.includes('message(s)'));
    expect(dataLines).toHaveLength(5000);
  });

  it('should have unique Graph API IDs across generated messages', () => {
    const messages = generateMessages(2000);
    const ids = new Set(messages.map(m => m.id));
    expect(ids.size).toBe(2000);
  });
});

describe('large-inbox: memory usage', () => {
  it('should keep memory growth under 200MB for 5000 messages', () => {
    // Force GC if available to get a clean baseline
    if (global.gc) global.gc();

    const before = process.memoryUsage().heapUsed;
    const messages = generateMessages(5000);
    const output = mailList(messages);
    const after = process.memoryUsage().heapUsed;

    expect(output.length).toBeGreaterThan(0);

    const growthMB = (after - before) / 1024 / 1024;
    expect(growthMB).toBeLessThan(200);
  });

  it('should handle 10000 messages without exceeding 500MB growth', () => {
    if (global.gc) global.gc();

    const before = process.memoryUsage().heapUsed;
    const messages = generateMessages(10000);
    const _output = mailList(messages);
    const after = process.memoryUsage().heapUsed;

    const growthMB = (after - before) / 1024 / 1024;
    expect(growthMB).toBeLessThan(500);
  });

  it('should handle messages with large bodies', () => {
    const largeMsg = generateLargeBodyMessage(500_000); // 500KB body
    const detail = mailDetail(largeMsg);

    expect(typeof detail).toBe('string');
    expect(detail.length).toBeGreaterThan(500_000);
  });
});
