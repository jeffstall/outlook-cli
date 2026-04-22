/**
 * F2: Watch mode soak test — stability over time.
 *
 * Tests that watch mode (delta polling loop) runs stably over an extended
 * period without memory leaks, missed events, or schedule drift.
 *
 * Gated by OUTLOOK_CLI_E2E=1 environment variable.
 * Duration configurable via SOAK_DURATION_MINUTES (default: 30).
 */

import { describe, it, expect } from 'vitest';

const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';
const SOAK_MINUTES = parseInt(process.env.SOAK_DURATION_MINUTES || '30', 10);
const SOAK_DURATION_MS = SOAK_MINUTES * 60 * 1000;

describe.skipIf(!E2E_ENABLED)('soak: watch mode stability', () => {
  it('should run delta polling loop stably', { timeout: SOAK_DURATION_MS + 120_000 }, async () => {
    const { resolveAccount } = await import('../../../src/node/accounts/manager.js');
    const { createGraphClient } = await import('../../../src/node/graph/client.js');
    const { executeDeltaQuery, buildMailDeltaUrl, createDeltaStore } = await import('../../../src/node/graph/delta.js');
    const { ThrottleRunner } = await import('../throttle-runner.js');

    const testAlias = process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'default';
    const { account, alias } = await resolveAccount(testAlias);
    const client = await createGraphClient(alias, {
      clientId: account.clientId,
      tenantId: account.tenantId,
    });

    const runner = new ThrottleRunner({ maxPerMinute: 20 });
    const store = createDeltaStore('soak-test');
    const pollIntervalMs = 60_000; // 1 minute between polls

    const metrics = {
      syncCycles: 0,
      totalChanged: 0,
      totalRemoved: 0,
      initialSync: false,
      errors: [],
      memorySamples: [],
      drifts: [],
    };

    const startTime = Date.now();
    let lastPoll = startTime;

    while (Date.now() - startTime < SOAK_DURATION_MS) {
      const now = Date.now();

      try {
        // Track schedule drift
        if (metrics.syncCycles > 0) {
          const actualInterval = now - lastPoll;
          metrics.drifts.push(Math.abs(actualInterval - pollIntervalMs));
        }
        lastPoll = now;

        // Sample memory
        metrics.memorySamples.push({
          cycle: metrics.syncCycles,
          timestamp: now,
          heapUsed: process.memoryUsage().heapUsed,
        });

        // Execute delta query
        const deltaUrl = buildMailDeltaUrl(client, 'Inbox');
        const result = await runner.execute(() =>
          executeDeltaQuery(client, 'mail:Inbox', deltaUrl, store)
        );

        if (result.isInitialSync) metrics.initialSync = true;
        metrics.totalChanged += result.changed.length;
        metrics.totalRemoved += result.removed.length;
        metrics.syncCycles++;

      } catch (err) {
        metrics.errors.push({
          cycle: metrics.syncCycles,
          error: err.message,
          code: err.code,
          time: new Date().toISOString(),
        });

        if (metrics.errors.length > 20) break;
      }

      await new Promise(resolve => setTimeout(resolve, pollIntervalMs));
    }

    // Assertions
    expect(metrics.syncCycles).toBeGreaterThan(0);
    expect(metrics.errors.length).toBeLessThan(metrics.syncCycles * 0.1);

    // Memory stability
    if (metrics.memorySamples.length > 5) {
      const first = metrics.memorySamples[0].heapUsed;
      const last = metrics.memorySamples[metrics.memorySamples.length - 1].heapUsed;
      const growthMB = (last - first) / 1024 / 1024;
      expect(growthMB).toBeLessThan(50);
    }

    // Schedule drift (skip first)
    if (metrics.drifts.length > 2) {
      const avgDrift = metrics.drifts.slice(1).reduce((a, b) => a + b, 0) / (metrics.drifts.length - 1);

      // Drift should be < 10% of interval
      expect(avgDrift).toBeLessThan(pollIntervalMs * 0.1);
    }

    console.log(`Watch soak complete: ${metrics.syncCycles} sync cycles`);
    console.log(`  Changed: ${metrics.totalChanged}, Removed: ${metrics.totalRemoved}`);
    console.log(`  Errors: ${metrics.errors.length}`);
    console.log(runner.report());
  });
});
