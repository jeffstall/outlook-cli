/**
 * F1: Real API soak test — continuous operation for 30+ minutes.
 *
 * This test continuously exercises the Graph API (list, read, search)
 * over an extended period to detect:
 * - Token refresh failures
 * - Memory leaks under sustained load
 * - Rate limiting behavior
 * - Connection pool exhaustion
 * - Accumulated error rates
 *
 * Gated by OUTLOOK_CLI_E2E=1 environment variable.
 * Duration configurable via SOAK_DURATION_MINUTES (default: 30).
 */

import { describe, it, expect } from 'vitest';

const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';
const SOAK_MINUTES = parseInt(process.env.SOAK_DURATION_MINUTES || '30', 10);
const SOAK_DURATION_MS = SOAK_MINUTES * 60 * 1000;
const CYCLE_INTERVAL_MS = 15_000; // 15 seconds between cycles

describe.skipIf(!E2E_ENABLED)('soak: real API continuous operation', () => {
  it('should sustain operations for the configured duration', { timeout: SOAK_DURATION_MS + 120_000 }, async () => {
    const { resolveAccount } = await import('../../../src/node/accounts/manager.js');
    const { createGraphClient } = await import('../../../src/node/graph/client.js');
    const { listMessages, getMessage, listFolders } = await import('../../../src/node/graph/mail.js');
    const { ThrottleRunner } = await import('../throttle-runner.js');

    const testAlias = process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'default';
    const { account, alias } = await resolveAccount(testAlias);
    const client = await createGraphClient(alias, {
      clientId: account.clientId,
      tenantId: account.tenantId,
    });

    const runner = new ThrottleRunner({ maxPerMinute: 30 });
    const metrics = {
      cycles: 0,
      listOps: 0,
      readOps: 0,
      folderOps: 0,
      errors: [],
      memorySamples: [],
    };

    const startTime = Date.now();

    while (Date.now() - startTime < SOAK_DURATION_MS) {
      try {
        // Sample memory
        metrics.memorySamples.push({
          timestamp: Date.now(),
          heapUsed: process.memoryUsage().heapUsed,
        });

        // List messages
        const result = await runner.execute(() => listMessages(client, { top: 10 }));
        metrics.listOps++;

        // Read first message if available
        if (result.messages.length > 0) {
          await runner.execute(() => getMessage(client, result.messages[0].id, { preferPlainText: true }));
          metrics.readOps++;
        }

        // List folders every 5 cycles
        if (metrics.cycles % 5 === 0) {
          await runner.execute(() => listFolders(client));
          metrics.folderOps++;
        }

        metrics.cycles++;
      } catch (err) {
        metrics.errors.push({ cycle: metrics.cycles, error: err.message, time: new Date().toISOString() });

        // Continue unless too many consecutive errors
        if (metrics.errors.length > 50) break;
      }

      await new Promise(resolve => setTimeout(resolve, CYCLE_INTERVAL_MS));
    }

    // Assertions
    expect(metrics.cycles).toBeGreaterThan(0);
    expect(metrics.errors.length).toBeLessThan(metrics.cycles * 0.1); // <10% error rate

    // Memory growth check
    if (metrics.memorySamples.length > 10) {
      const first = metrics.memorySamples[0].heapUsed;
      const last = metrics.memorySamples[metrics.memorySamples.length - 1].heapUsed;
      const growthMB = (last - first) / 1024 / 1024;

      // Allow up to 100MB growth over the soak duration
      expect(growthMB).toBeLessThan(100);
    }

    console.log(`Soak test complete: ${metrics.cycles} cycles, ${metrics.errors.length} errors`);
    console.log(runner.report());
  });
});
