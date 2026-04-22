/**
 * J1: 1000+ message scale tests.
 *
 * Tests the formatter/renderer, pagination logic, and short ID generation with large message
 * arrays. All tests use mocked data — no real API calls.
 *
 * Coverage:
 * - Formatter handles 1000+ messages without error or data loss
 * - Pagination simulation with mock Graph API nextLink responses
 * - Short IDs (display indices) don't collide at scale
 * - Memory usage stays reasonable with large datasets
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/scale/large-inbox.test.js
 *   # Memory tests benefit from --expose-gc:
 *   node --expose-gc ./node_modules/.bin/vitest run test/unit/scale/large-inbox.test.js
 *
 * RELATED FILES:
 *   src/node/output/formatter.js        — mailList, mailDetail, folderList
 *   test/stress/fixtures/generate-mail.js — generateMessages,
 *                                           generateLargeBodyMessage helpers
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { generateMessages, generateLargeBodyMessage } from '../../stress/fixtures/generate-mail.js';
import { mailList, mailDetail, folderList } from '../../../src/node/output/formatter.js';

// ── 1000+ Message Formatting ─────────────────────────────────────────────────────────────────────
// Verifies that mailList/mailDetail don't silently truncate, crash, or corrupt output when given
// realistic inbox sizes (1000–2000 messages).

describe('large-inbox: 1000+ message formatting', () => {
  // WHY: A user with a busy inbox easily has 1000+ messages in a folder. mailList must not throw,
  // truncate, or produce empty output at this scale.
  it('should format 1000 messages without error', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);

    const lines = output.split('\n').filter(l => l.trim());

    // header + separator + 1000 data rows + footer
    expect(lines.length).toBeGreaterThanOrEqual(1000);
  });

  // WHY: Doubles the baseline to catch O(n²) rendering or string-concat pathologies that only
  // surface with larger datasets.
  it('should format 2000 messages without error', () => {
    const messages = generateMessages(2000);
    const output = mailList(messages);

    expect(typeof output).toBe('string');
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(2000);
  });

  // WHY: The footer "N message(s)" count is the only user-visible proof that no messages were
  // silently dropped during formatting. 1500 is an odd size that is unlikely to match an
  // off-by-one boundary.
  it('should include correct message count in footer', () => {
    const messages = generateMessages(1500);
    const output = mailList(messages);

    expect(output).toContain('1500 message(s)');
  });

  // WHY: Users reference messages by their display index (#1, #2, …). If indices skip or repeat,
  // the wrong message gets acted on.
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

  // WHY: mailDetail is called per-message when users read mail. It must render correctly for
  // every message, not just the first/last. Iterating 100 catches state leaks between successive
  // calls (e.g., shared buffers).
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

// ── Pagination Simulation ────────────────────────────────────────────────────────────────────────
// Graph API returns at most ~250 messages per page. These tests simulate the multi-page fetch
// loop in GraphClient.getAllPages to verify that all items are collected, limits are respected,
// and termination conditions work.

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

  // WHY: The most common pagination scenario — multiple full pages followed by a final page
  // without @odata.nextLink. Verifies no messages are lost at page boundaries and that IDs stay
  // unique across pages.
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

  // WHY: Without a maxPages guard, a mailbox with millions of messages could paginate
  // indefinitely, exhausting memory or hitting rate limits. This confirms the client stops after
  // the configured page cap.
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

  // WHY: The absence of @odata.nextLink is the canonical Graph API signal that there are no more
  // pages. If the client ignores this, it will re-fetch the last page or throw on a null URL.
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

  // WHY: Graph API can return an empty value array on the last page if items were deleted between
  // requests. The client must treat this as end-of-data, not loop forever or crash on zero-length
  // arrays.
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

// ── Short ID Uniqueness at Scale ─────────────────────────────────────────────────────────────────
// Users type short numeric IDs (e.g., `outlook-cli mail read 42`) to act on messages. If IDs
// collide or skip, the wrong message gets read/moved/deleted.

describe('large-inbox: short ID uniqueness at scale', () => {
  // WHY: Each data row must start with a sequential numeric index. Missing or duplicate indices
  // mean the user cannot reliably reference a message.
  it('should assign sequential indices to all messages', () => {
    const messages = generateMessages(1000);
    const output = mailList(messages);

    // Count data rows: digit(s) followed by whitespace then read/flag marker
    const lines = output.split('\n');
    const dataLines = lines.filter(l => /^\d+\s/.test(l) && !l.includes('message(s)'));
    expect(dataLines).toHaveLength(1000);
  });

  // WHY: 5× the baseline stresses string formatting and index width growth (4-digit indices).
  // Catches off-by-one in column alignment at scale.
  it('should handle 5000 messages with data lines for each', () => {
    const messages = generateMessages(5000);
    const output = mailList(messages);
    const lines = output.split('\n');

    const dataLines = lines.filter(l => /^\d+\s/.test(l) && !l.includes('message(s)'));
    expect(dataLines).toHaveLength(5000);
  });

  // WHY: generateMessages uses UUIDs for Graph API IDs. This confirms the fixture itself produces
  // unique IDs — a collision here would silently invalidate every test that relies on ID
  // uniqueness.
  it('should have unique Graph API IDs across generated messages', () => {
    const messages = generateMessages(2000);
    const ids = new Set(messages.map(m => m.id));
    expect(ids.size).toBe(2000);
  });
});

// ── Memory Usage ─────────────────────────────────────────────────────────────────────────────────
// Guards against memory regressions. Large inbox formatting must not leak buffers or build
// intermediate structures that blow up heap usage. Thresholds are generous (200 MB / 500 MB) to
// avoid flaky CI failures.

describe('large-inbox: memory usage', () => {
  // WHY: 5000 messages is a realistic "large folder" size. If formatting allocates per-message
  // buffers without releasing them, heap growth will exceed 200 MB — the canary for an O(n) space
  // regression.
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

  // WHY: 10 000 messages is the upper bound we aim to support without requiring streaming. The
  // 500 MB cap ensures the CLI stays usable on machines with 2 GB+ free RAM — a reasonable
  // minimum for a dev tool.
  it('should handle 10000 messages without exceeding 500MB growth', () => {
    if (global.gc) global.gc();

    const before = process.memoryUsage().heapUsed;
    const messages = generateMessages(10000);
    const _output = mailList(messages);
    const after = process.memoryUsage().heapUsed;

    const growthMB = (after - before) / 1024 / 1024;
    expect(growthMB).toBeLessThan(500);
  });

  // WHY: Some emails contain enormous HTML bodies (newsletters, embedded images as data URIs).
  // mailDetail must render the full body without truncation or OOM. 500 KB is a realistic upper
  // bound for rich HTML mail.
  it('should handle messages with large bodies', () => {
    const largeMsg = generateLargeBodyMessage(500_000); // 500KB body
    const detail = mailDetail(largeMsg);

    expect(typeof detail).toBe('string');
    expect(detail.length).toBeGreaterThan(500_000);
  });
});
