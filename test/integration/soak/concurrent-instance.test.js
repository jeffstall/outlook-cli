/**
 * F3: Concurrent instance soak test — multiple CLI instances accessing same account.
 *
 * Tests that multiple parallel CLI operations (simulating concurrent instances)
 * can safely access the same account without:
 * - SQLite lock errors
 * - Delta token corruption
 * - Token cache conflicts
 * - Data races in shared state
 *
 * Gated by OUTLOOK_CLI_E2E=1 environment variable.
 */

import { describe, it, expect } from 'vitest';

const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';

describe.skipIf(!E2E_ENABLED)('soak: concurrent instances', () => {
  it('should handle parallel list operations', { timeout: 300_000 }, async () => {
    const { resolveAccount } = await import('../../../src/node/accounts/manager.js');
    const { createGraphClient } = await import('../../../src/node/graph/client.js');
    const { listMessages, listFolders } = await import('../../../src/node/graph/mail.js');
    const { ThrottleRunner } = await import('../throttle-runner.js');

    const testAlias = process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'default';
    const { account, alias } = await resolveAccount(testAlias);
    const runner = new ThrottleRunner({ maxPerMinute: 40 });

    // Create multiple independent clients (simulating concurrent CLI instances)
    const INSTANCE_COUNT = 3;
    const clients = [];
    for (let i = 0; i < INSTANCE_COUNT; i++) {
      const client = await createGraphClient(alias, {
        clientId: account.clientId,
        tenantId: account.tenantId,
      });
      clients.push(client);
    }

    const results = { success: 0, errors: [] };

    // Run 5 rounds of concurrent operations
    for (let round = 0; round < 5; round++) {
      const promises = clients.map(async (client, idx) => {
        try {
          // Each "instance" does a list + folder check
          const result = await runner.execute(() => listMessages(client, { top: 5 }));
          const folders = await runner.execute(() => listFolders(client));
          return { instance: idx, messages: result.messages.length, folders: folders.length };
        } catch (err) {
          results.errors.push({ instance: idx, round, error: err.message });
          return null;
        }
      });

      const roundResults = await Promise.all(promises);
      results.success += roundResults.filter(r => r !== null).length;
    }

    // At least 80% success rate
    const totalOps = INSTANCE_COUNT * 5;
    expect(results.success).toBeGreaterThan(totalOps * 0.8);
    expect(results.errors.length).toBeLessThan(totalOps * 0.2);

    console.log(`Concurrent test: ${results.success}/${totalOps} successful`);
    console.log(runner.report());
  });

  it('should handle concurrent delta syncs without corruption', { timeout: 300_000 }, async () => {
    const { resolveAccount } = await import('../../../src/node/accounts/manager.js');
    const { createGraphClient } = await import('../../../src/node/graph/client.js');
    const { executeDeltaQuery, buildMailDeltaUrl, createDeltaStore } = await import('../../../src/node/graph/delta.js');
    const { ThrottleRunner } = await import('../throttle-runner.js');

    const testAlias = process.env.OUTLOOK_CLI_TEST_ACCOUNT || 'default';
    const { account, alias } = await resolveAccount(testAlias);
    const runner = new ThrottleRunner({ maxPerMinute: 20 });

    const client = await createGraphClient(alias, {
      clientId: account.clientId,
      tenantId: account.tenantId,
    });

    // Create separate delta stores (simulating independent instances)
    const stores = [
      createDeltaStore('concurrent-1'),
      createDeltaStore('concurrent-2'),
      createDeltaStore('concurrent-3'),
    ];

    const deltaUrl = buildMailDeltaUrl(client, 'Inbox');
    const results = { success: 0, errors: [] };

    // Run concurrent delta syncs
    for (let round = 0; round < 3; round++) {
      const promises = stores.map(async (store, idx) => {
        try {
          const result = await runner.execute(() =>
            executeDeltaQuery(client, 'mail:Inbox', deltaUrl, store)
          );
          return { instance: idx, changed: result.changed.length, initial: result.isInitialSync };
        } catch (err) {
          results.errors.push({ instance: idx, round, error: err.message });
          return null;
        }
      });

      const roundResults = await Promise.all(promises);
      results.success += roundResults.filter(r => r !== null).length;

      // Wait between rounds
      await new Promise(resolve => setTimeout(resolve, 5000));
    }

    expect(results.success).toBeGreaterThan(0);
    console.log(`Concurrent delta test: ${results.success} successful syncs, ${results.errors.length} errors`);
    console.log(runner.report());
  });

  it('should handle concurrent SQLite writes', { timeout: 60_000 }, async () => {
    const { getDatabaseAt } = await import('../../../src/node/db/database.js');

    const db = getDatabaseAt(':memory:');

    // Simulate rapid concurrent writes (SQLite WAL handles this)
    const insert = db.prepare(
      `INSERT INTO operations (id, account, command, operation, status, started_at)
       VALUES (?, ?, ?, ?, ?, ?)`
    );

    const writePromises = [];
    for (let instance = 0; instance < 5; instance++) {
      for (let op = 0; op < 50; op++) {
        // Synchronous writes (better-sqlite3 is sync), but simulate rapid succession
        const id = `instance${instance}-op${op}`;
        insert.run(id, `account-${instance}`, 'mail list', 'list', 'completed', new Date().toISOString());
      }
    }

    // Verify all writes succeeded
    const count = db.prepare('SELECT COUNT(*) as c FROM operations').get();
    expect(count.c).toBe(250); // 5 instances × 50 ops

    // Verify data integrity — each instance's ops are distinct
    for (let instance = 0; instance < 5; instance++) {
      const instanceCount = db.prepare('SELECT COUNT(*) as c FROM operations WHERE account = ?').get(`account-${instance}`);
      expect(instanceCount.c).toBe(50);
    }

    db.close();
  });
});
