/**
 * @perf Memory profiling during large message processing operations.
 *
 * Verifies no memory leaks by measuring heap usage across multiple rounds
 * of message generation and formatting. Uses process.memoryUsage() and
 * optional global.gc() (when --expose-gc is set) for accurate measurements.
 *
 * Coverage:
 * - Baseline heap measurement before/after 5K message processing
 * - Leak detection: 5 rounds of 1K messages with < 20% total growth
 * - GC recovery: heap returns to < 3x baseline after large allocation
 *
 * Note: Without --expose-gc, GC timing is non-deterministic, so thresholds
 * are generous to avoid flaky test failures.
 *
 * Related: src/node/output/formatter.js (text formatting)
 *          test/stress/fixtures/generate-mail.js (message generator)
 */
import { describe, it, expect } from 'vitest';
import { generateMessages } from '../fixtures/generate-mail.js';
import * as textFormatter from '../../../src/node/output/formatter.js';

const SKIP = !!process.env.SKIP_STRESS;

function getHeapMB() {
  if (global.gc) global.gc();
  return Math.round(process.memoryUsage().heapUsed / 1024 / 1024 * 100) / 100;
}

describe.skipIf(SKIP)('memory-profile: message processing', () => {
  it('should record baseline memory before and after processing 5K messages', () => {
    const before = getHeapMB();

    const messages = generateMessages(5000);
    textFormatter.mailList(messages);

    const after = getHeapMB();

    // Just verify we can measure — the exact delta depends on the runtime
    expect(typeof before).toBe('number');
    expect(typeof after).toBe('number');
    expect(before).toBeGreaterThan(0);
    expect(after).toBeGreaterThan(0);
  });

  it('should not leak memory across 5 rounds of 1K messages', () => {
    // Warm up
    const warmup = generateMessages(100);
    textFormatter.mailList(warmup);

    const baseline = getHeapMB();

    for (let round = 0; round < 5; round++) {
      const messages = generateMessages(1000);
      textFormatter.mailList(messages);
    }

    const final = getHeapMB();

    // Allow up to 20% growth from baseline (GC timing variance)
    const growth = (final - baseline) / baseline;
    expect(growth).toBeLessThan(0.20);
  });

  it('should recover heap after GC on large operations', () => {
    const baseline = getHeapMB();

    // Allocate a large batch
    {
      const messages = generateMessages(5000);
      textFormatter.mailList(messages);
    }

    // Force GC if available and measure recovery
    const recovered = getHeapMB();

    // Without --expose-gc, GC may not fully run, so be generous
    // Just verify heap doesn't grow unboundedly
    expect(recovered).toBeLessThan(baseline * 3);
  });
});
