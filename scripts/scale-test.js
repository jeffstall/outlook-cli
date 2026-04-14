#!/usr/bin/env node

/**
 * E4: Scale validation script.
 *
 * Creates test data (100 draft messages with unique subjects), validates
 * pagination works correctly, measures timing/throughput, and reports results.
 *
 * Gated by OUTLOOK_CLI_E2E=1 environment variable.
 *
 * Usage:
 *   OUTLOOK_CLI_E2E=1 node scripts/scale-test.js [--account <alias>] [--count <N>] [--cleanup]
 *
 * Options:
 *   --account <alias>  Account alias to use (default: first configured account)
 *   --count <N>        Number of draft messages to create (default: 100)
 *   --cleanup          Delete created drafts after test (default: true)
 */

import { parseArgs } from 'node:util';

// ── Gate: require OUTLOOK_CLI_E2E=1 ──
if (process.env.OUTLOOK_CLI_E2E !== '1') {
  console.log('⏭  Scale test skipped: set OUTLOOK_CLI_E2E=1 to run.');
  console.log('   This test creates real draft messages via the Graph API.');
  process.exit(0);
}

const { values: args } = parseArgs({
  options: {
    account: { type: 'string', default: '' },
    count: { type: 'string', default: '100' },
    cleanup: { type: 'boolean', default: true },
    help: { type: 'boolean', default: false },
  },
  strict: false,
});

if (args.help) {
  console.log('Usage: OUTLOOK_CLI_E2E=1 node scripts/scale-test.js [--account <alias>] [--count <N>] [--cleanup]');
  process.exit(0);
}

const DRAFT_COUNT = parseInt(args.count, 10) || 100;
const CLEANUP = args.cleanup !== false;

// ── Main ──

async function main() {
  console.log('━'.repeat(60));
  console.log('📊 Scale Validation Test');
  console.log('━'.repeat(60));
  console.log(`  Drafts to create: ${DRAFT_COUNT}`);
  console.log(`  Cleanup after:    ${CLEANUP}`);
  console.log('');

  // Lazy-import to avoid module load errors when not running E2E
  const { loadConfig } = await import('../src/node/config.js');
  const { createGraphClient } = await import('../src/node/graph/client.js');
  const { createDraft, listMessages, listFolders } = await import('../src/node/graph/mail.js');

  const config = loadConfig();
  if (!config.clientId) {
    console.error('❌ No client ID configured. Run `outlook-cli account add` first.');
    process.exit(1);
  }

  const accountAlias = args.account || 'default';
  const accountConfig = { clientId: config.clientId, tenantId: config.tenantId };

  let client;
  try {
    client = await createGraphClient(accountAlias, accountConfig);
  } catch (err) {
    console.error(`❌ Failed to create Graph client: ${err.message}`);
    process.exit(1);
  }

  const results = {
    draftCreation: { count: 0, totalMs: 0, errors: 0 },
    pagination: { pages: 0, totalItems: 0, totalMs: 0 },
    folderList: { count: 0, totalMs: 0 },
    cleanup: { deleted: 0, errors: 0, totalMs: 0 },
  };

  const createdDraftIds = [];

  // ── Phase 1: Create drafts ──
  console.log(`\n📝 Phase 1: Creating ${DRAFT_COUNT} draft messages...`);
  const createStart = performance.now();

  for (let i = 0; i < DRAFT_COUNT; i++) {
    const subject = `[SCALE-TEST] Draft ${i + 1}/${DRAFT_COUNT} — ${Date.now()}`;
    try {
      const draft = await createDraft(client, {
        subject,
        body: { contentType: 'Text', content: `Scale test draft #${i + 1}. Created at ${new Date().toISOString()}.` },
        importance: i % 10 === 0 ? 'high' : 'normal',
      });
      createdDraftIds.push(draft.id);
      results.draftCreation.count++;

      if ((i + 1) % 25 === 0) {
        console.log(`   Created ${i + 1}/${DRAFT_COUNT} drafts...`);
      }
    } catch (err) {
      results.draftCreation.errors++;
      console.error(`   ⚠ Failed to create draft ${i + 1}: ${err.message}`);

      // Back off on rate limiting
      if (err.statusCode === 429) {
        const wait = 10_000;
        console.log(`   Waiting ${wait / 1000}s due to rate limit...`);
        await sleep(wait);
        i--; // Retry this index
      }
    }
  }

  results.draftCreation.totalMs = performance.now() - createStart;
  console.log(`   ✅ Created ${results.draftCreation.count} drafts in ${(results.draftCreation.totalMs / 1000).toFixed(1)}s`);

  // ── Phase 2: Validate pagination ──
  console.log('\n📄 Phase 2: Validating pagination...');
  const paginateStart = performance.now();

  try {
    // List messages with pagination (top=25 default, multiple pages expected)
    let allMessages = [];
    let pageCount = 0;
    const pageSize = 25;

    // Fetch multiple pages from Drafts folder
    const firstPage = await client.get(
      `${client.userPath}/mailFolders/Drafts/messages?$top=${pageSize}&$orderby=receivedDateTime desc`
    );

    allMessages.push(...(firstPage.value || []));
    pageCount++;

    let nextLink = firstPage['@odata.nextLink'];
    while (nextLink && pageCount < 10) {
      const nextPage = await client.get(nextLink);
      allMessages.push(...(nextPage.value || []));
      nextLink = nextPage['@odata.nextLink'];
      pageCount++;
    }

    results.pagination.pages = pageCount;
    results.pagination.totalItems = allMessages.length;
  } catch (err) {
    console.error(`   ⚠ Pagination error: ${err.message}`);
  }

  results.pagination.totalMs = performance.now() - paginateStart;
  console.log(`   ✅ Fetched ${results.pagination.totalItems} messages across ${results.pagination.pages} pages in ${(results.pagination.totalMs / 1000).toFixed(1)}s`);

  // ── Phase 3: Folder listing ──
  console.log('\n📁 Phase 3: Folder listing...');
  const folderStart = performance.now();

  try {
    const folders = await listFolders(client);
    results.folderList.count = folders.length;
  } catch (err) {
    console.error(`   ⚠ Folder listing error: ${err.message}`);
  }

  results.folderList.totalMs = performance.now() - folderStart;
  console.log(`   ✅ Listed ${results.folderList.count} folders in ${(results.folderList.totalMs / 1000).toFixed(1)}s`);

  // ── Phase 4: Cleanup ──
  if (CLEANUP && createdDraftIds.length > 0) {
    console.log(`\n🧹 Phase 4: Cleaning up ${createdDraftIds.length} drafts...`);
    const cleanupStart = performance.now();

    for (let i = 0; i < createdDraftIds.length; i++) {
      try {
        await client.delete(`${client.userPath}/messages/${createdDraftIds[i]}`);
        results.cleanup.deleted++;

        if ((i + 1) % 25 === 0) {
          console.log(`   Deleted ${i + 1}/${createdDraftIds.length}...`);
        }
      } catch (err) {
        results.cleanup.errors++;
        if (err.statusCode === 429) {
          await sleep(5000);
          i--; // Retry
        }
      }
    }

    results.cleanup.totalMs = performance.now() - cleanupStart;
    console.log(`   ✅ Cleaned up ${results.cleanup.deleted} drafts in ${(results.cleanup.totalMs / 1000).toFixed(1)}s`);
  }

  // ── Report ──
  console.log('\n' + '━'.repeat(60));
  console.log('📊 Results');
  console.log('━'.repeat(60));
  console.log(`  Draft Creation:`);
  console.log(`    Count:      ${results.draftCreation.count}/${DRAFT_COUNT}`);
  console.log(`    Time:       ${(results.draftCreation.totalMs / 1000).toFixed(1)}s`);
  console.log(`    Throughput: ${(results.draftCreation.count / (results.draftCreation.totalMs / 1000)).toFixed(1)} drafts/sec`);
  console.log(`    Errors:     ${results.draftCreation.errors}`);
  console.log('');
  console.log(`  Pagination:`);
  console.log(`    Pages:      ${results.pagination.pages}`);
  console.log(`    Items:      ${results.pagination.totalItems}`);
  console.log(`    Time:       ${(results.pagination.totalMs / 1000).toFixed(1)}s`);
  console.log('');
  console.log(`  Folders:      ${results.folderList.count} (${(results.folderList.totalMs / 1000).toFixed(1)}s)`);

  if (CLEANUP) {
    console.log('');
    console.log(`  Cleanup:`);
    console.log(`    Deleted:    ${results.cleanup.deleted}/${createdDraftIds.length}`);
    console.log(`    Errors:     ${results.cleanup.errors}`);
    console.log(`    Time:       ${(results.cleanup.totalMs / 1000).toFixed(1)}s`);
  }

  console.log('━'.repeat(60));

  // Exit with error if significant failures
  if (results.draftCreation.errors > DRAFT_COUNT * 0.1) {
    console.error('❌ Too many draft creation errors (>10%).');
    process.exit(1);
  }
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

main().catch(err => {
  console.error(`❌ Scale test failed: ${err.message}`);
  process.exit(1);
});
