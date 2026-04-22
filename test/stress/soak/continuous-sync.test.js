/**
 * @soak Continuous delta sync stability test.
 *
 * Simulates rapid delta sync cycles (100+ cycles) to verify:
 * - Delta tokens progress monotonically (each cycle produces a unique token)
 * - No duplicate event processing across cycles
 * - Memory remains stable across cycles (< 20% growth from baseline)
 * - Cycle count matches expectations
 *
 * This test mocks the delta sync pattern used by the watcher without
 * importing the real Graph API client. It exercises the same data flow:
 *   1. Receive a batch of changed messages
 *   2. Track which messages have been seen
 *   3. Update the delta token for the next cycle
 *   4. Repeat
 *
 * Related: src/node/graph/delta.js (delta query engine)
 *          src/node/watch/watcher.js (watch loop that calls delta queries)
 */
import { describe, it, expect } from 'vitest';

const SKIP = !!process.env.SKIP_STRESS;

/**
 * Simulate a single delta sync response.
 * Produces a batch of messages with globally unique IDs and a unique delta token.
 *
 * @param {number} cycle - Cycle number (determines message ID range)
 * @param {number} batchSize - Number of messages in this batch
 * @returns {{ changed: object[], deltaToken: string }}
 */
function mockDeltaResponse(cycle, batchSize) {
  const changed = [];
  for (let i = 0; i < batchSize; i++) {
    const globalId = cycle * 100 + i;
    changed.push({
      id: `msg-${globalId}`,
      subject: `Delta sync message #${globalId}`,
      from: { emailAddress: { address: `sender${cycle}@example.com`, name: `Sender ${cycle}` } },
      receivedDateTime: new Date(Date.now() - (100 - cycle) * 60000).toISOString(),
      isRead: i % 2 === 0,
      bodyPreview: `Preview for message ${globalId}`,
    });
  }
  return {
    changed,
    deltaToken: `delta-${cycle}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
  };
}

// ── CONTINUOUS DELTA SYNC STABILITY ─────────────────────────────────

describe.skipIf(SKIP)('soak: continuous delta sync stability', () => {
  const CYCLE_COUNT = 100;

  // WHY: Delta tokens are opaque cursors from the Graph API — if two cycles
  // return the same token, the second cycle replays old changes. Duplicate
  // message IDs cause double-notifications in watch mode.
  // IF THIS FAILS: mockDeltaResponse is producing colliding IDs or tokens,
  // or the dedup Set logic lost an entry mid-loop.
  it('should process 100 delta sync cycles with no duplicate messages', { timeout: 60000 }, () => {
    const allProcessedIds = new Set();
    const deltaTokens = [];
    let totalMessages = 0;

    for (let cycle = 0; cycle < CYCLE_COUNT; cycle++) {
      // Each cycle returns 5-10 messages (deterministic based on cycle)
      const batchSize = 5 + (cycle % 6);
      const response = mockDeltaResponse(cycle, batchSize);

      // Track delta tokens — each must be unique
      deltaTokens.push(response.deltaToken);

      // Process messages — check for duplicates
      for (const msg of response.changed) {
        expect(allProcessedIds.has(msg.id)).toBe(false);
        allProcessedIds.add(msg.id);
        totalMessages++;
      }
    }

    // --- Verify delta token progression ---
    // All tokens should be unique (no re-use)
    const uniqueTokens = new Set(deltaTokens);
    expect(uniqueTokens.size).toBe(CYCLE_COUNT);

    // Each consecutive token should differ from the previous
    for (let i = 1; i < deltaTokens.length; i++) {
      expect(deltaTokens[i]).not.toBe(deltaTokens[i - 1]);
    }

    // --- Verify no duplicates ---
    expect(allProcessedIds.size).toBe(totalMessages);

    // --- Verify expected message count ---
    // Batch sizes cycle through 5,6,7,8,9,10 → average 7.5 per cycle
    const expectedMin = CYCLE_COUNT * 5;
    const expectedMax = CYCLE_COUNT * 10;
    expect(totalMessages).toBeGreaterThanOrEqual(expectedMin);
    expect(totalMessages).toBeLessThanOrEqual(expectedMax);
  });

  // WHY: The watch loop runs indefinitely in production. If per-cycle
  // allocations (message objects, token strings) are never reclaimed, heap
  // growth compounds and the process eventually OOMs. A 20% ceiling over
  // 100 cycles proves the GC can keep up with the allocation rate.
  // IF THIS FAILS: a closure or collection is retaining references to
  // per-cycle data that should be garbage-collected between iterations.
  it('should maintain stable memory across 100 sync cycles', { timeout: 60000 }, () => {
    // Force GC if available to get accurate baseline
    if (global.gc) global.gc();
    const baselineHeap = process.memoryUsage().heapUsed;

    const processedIds = new Set();

    for (let cycle = 0; cycle < CYCLE_COUNT; cycle++) {
      const batchSize = 5 + (cycle % 6);
      const response = mockDeltaResponse(cycle, batchSize);

      for (const msg of response.changed) {
        processedIds.add(msg.id);
      }
    }

    // Force GC again if available
    if (global.gc) global.gc();
    const finalHeap = process.memoryUsage().heapUsed;

    // Memory growth should be < 20% over baseline
    // The Set of IDs will grow, but the per-cycle allocations should be reclaimed
    const growthRatio = (finalHeap - baselineHeap) / Math.max(baselineHeap, 1);
    expect(growthRatio).toBeLessThan(0.20);
  });

  // WHY: In production, watch polls on a tight interval (e.g. every 30s).
  // If rapid sequential calls share or reuse state from a previous cycle,
  // stale tokens cause the API to return already-seen changes. This test
  // also validates that every message has well-formed fields so downstream
  // renderers and rule matchers never receive malformed data.
  // IF THIS FAILS: token generation has a time-based collision, or the
  // message factory is emitting objects with missing/invalid fields.
  it('should handle rapid sequential sync cycles without accumulation', { timeout: 60000 }, () => {
    // Simulate rapid-fire syncs where each cycle's data is immediately "consumed"
    let lastToken = null;
    let cyclesCompleted = 0;

    for (let cycle = 0; cycle < CYCLE_COUNT; cycle++) {
      const response = mockDeltaResponse(cycle, 5 + (cycle % 6));

      // Verify token changed from last cycle
      if (lastToken !== null) {
        expect(response.deltaToken).not.toBe(lastToken);
      }
      lastToken = response.deltaToken;

      // Verify message IDs are well-formed
      for (const msg of response.changed) {
        expect(msg.id).toMatch(/^msg-\d+$/);
        expect(msg.subject).toBeTruthy();
        expect(msg.from.emailAddress.address).toContain('@');
      }

      cyclesCompleted++;
    }

    expect(cyclesCompleted).toBe(CYCLE_COUNT);
  });

  // WHY: Watch rules may depend on predictable batch boundaries (e.g.
  // "process up to N messages per poll"). If mockDeltaResponse silently
  // drops or duplicates items, downstream batch-size assumptions break and
  // condition matching becomes non-deterministic. The 5-10 range also
  // mirrors realistic Graph API page sizes.
  // IF THIS FAILS: the batchSize formula diverged from the mock's array
  // construction, or changed.length no longer equals the requested count.
  it('should produce consistent batch sizes across cycles', { timeout: 60000 }, () => {
    const batchSizes = [];

    for (let cycle = 0; cycle < CYCLE_COUNT; cycle++) {
      const batchSize = 5 + (cycle % 6);
      const response = mockDeltaResponse(cycle, batchSize);
      batchSizes.push(response.changed.length);

      // Each batch should contain exactly the requested number of messages
      expect(response.changed.length).toBe(batchSize);
    }

    // Verify the distribution of batch sizes (5 through 10, cycling)
    const uniqueSizes = new Set(batchSizes);
    expect(uniqueSizes.size).toBe(6); // 5, 6, 7, 8, 9, 10
    expect(Math.min(...uniqueSizes)).toBe(5);
    expect(Math.max(...uniqueSizes)).toBe(10);
  });
});
