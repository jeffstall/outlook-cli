/**
 * Multi-job watch manager.
 *
 * Loads a watch config, creates shared GraphClients per unique account,
 * starts independent WatchJob instances, and coordinates graceful shutdown.
 *
 * ARCHITECTURE:
 *   ┌──────────────────────────────────────────────────┐
 *   │  WatchManager                                    │
 *   │                                                  │
 *   │  ┌────────────┐  ┌────────────┐  ┌────────────┐ │
 *   │  │ WatchJob 1 │  │ WatchJob 2 │  │ WatchJob N │ │
 *   │  │ mail/Inbox │  │ calendar   │  │ mail/Sent  │ │
 *   │  │ every 60s  │  │ cron 5min  │  │ at 9:00    │ │
 *   │  └─────┬──────┘  └─────┬──────┘  └─────┬──────┘ │
 *   │        │               │               │        │
 *   │        ▼               ▼               ▼        │
 *   │  ┌──────────────────────────────────────────┐   │
 *   │  │      Shared GraphClients (per account)   │   │
 *   │  └──────────────────────────────────────────┘   │
 *   └──────────────────────────────────────────────────┘
 *
 * Each WatchJob runs its own schedule loop independently:
 *   1. Wait for next scheduled time
 *   2. Run delta sync for its resource
 *   3. Evaluate rules against changes
 *   4. Execute matched actions
 *   5. Repeat until shutdown
 */

import { loadWatchConfig } from './config.js';
import { parseSchedule } from './schedule.js';
import { evaluateRules } from './rules.js';
import { executeActions, normalizeMailEventData, normalizeCalendarEventData } from './actions.js';
import {
  executeDeltaQuery,
  buildMailDeltaUrl,
  buildCalendarDeltaUrl,
  createDeltaStore,
} from '../graph/delta.js';

/**
 * Start the multi-job watch manager.
 *
 * @param {string} configPath - Path to the watch config JSON file
 * @param {object} options - Manager options
 * @param {Function} options.createClient - Function(account) → GraphClient.
 *   Injected to allow the CLI layer to handle auth and account resolution.
 * @param {AbortSignal} [options.signal] - AbortSignal for graceful shutdown
 * @param {Function} [options.log] - Logging function (defaults to console.log)
 */
export async function startWatchManager(configPath, options = {}) {
  const log = options.log || console.log;
  const config = loadWatchConfig(configPath);

  log(`Loaded watch config with ${config.watches.length} watch job(s)`);

  // Create shared GraphClients — one per unique account
  const clients = new Map();
  if (options.createClient) {
    for (const watch of config.watches) {
      if (!clients.has(watch.account)) {
        const client = await options.createClient(watch.account);
        clients.set(watch.account, client);
      }
    }
  }

  // Set up graceful shutdown
  const abortController = new AbortController();
  let running = true;

  const handleShutdown = () => {
    running = false;
    abortController.abort();
    log('WatchManager shutting down...');
  };

  if (options.signal) {
    options.signal.addEventListener('abort', handleShutdown, { once: true });
  }
  process.on('SIGINT', handleShutdown);
  process.on('SIGTERM', handleShutdown);

  // Start all watch jobs concurrently
  const jobs = config.watches.map(watchConfig => {
    const client = clients.get(watchConfig.account);
    return runWatchJob(watchConfig, client, {
      signal: abortController.signal,
      log,
      isRunning: () => running,
    });
  });

  try {
    await Promise.allSettled(jobs);
  } finally {
    process.removeListener('SIGINT', handleShutdown);
    process.removeListener('SIGTERM', handleShutdown);
  }

  log('WatchManager stopped.');
}

/**
 * Run a single watch job loop.
 *
 * Each job independently follows its schedule, runs delta syncs, evaluates
 * rules, and executes matched actions.
 *
 * @param {object} watchConfig - Validated watch config entry
 * @param {object} client - GraphClient for this job's account
 * @param {object} opts - Runtime options
 * @param {AbortSignal} opts.signal - Abort signal
 * @param {Function} opts.log - Logger
 * @param {Function} opts.isRunning - Returns false when manager is shutting down
 */
async function runWatchJob(watchConfig, client, opts) {
  const { log, isRunning } = opts;
  const jobId = watchConfig.id;
  const schedule = parseSchedule(watchConfig.schedule);
  const store = createDeltaStore(`${watchConfig.account}-${jobId}`);

  log(`[${jobId}] Starting — ${watchConfig.resource} on ${watchConfig.account}, schedule: ${watchConfig.schedule}`);

  // Initial sync (silent — establish baseline)
  if (client) {
    try {
      const deltaUrl = buildDeltaUrl(client, watchConfig);
      const resourceKey = buildResourceKey(watchConfig);
      await executeDeltaQuery(client, resourceKey, deltaUrl, store);
      log(`[${jobId}] Initial sync complete`);
    } catch (err) {
      log(`[${jobId}] Initial sync failed: ${err.message}`);
    }
  }

  // Watch loop
  while (isRunning()) {
    const delay = schedule.nextRunIn();
    await interruptibleSleep(delay, () => !isRunning());

    if (!isRunning()) break;

    try {
      await runJobCycle(watchConfig, client, store, opts);
    } catch (err) {
      log(`[${jobId}] Sync error: ${err.message}`);
    }
  }

  log(`[${jobId}] Stopped`);
}

/**
 * Execute one cycle of a watch job: delta sync → evaluate rules → execute actions.
 *
 * @param {object} watchConfig - Watch config entry
 * @param {object} client - GraphClient
 * @param {object} store - DeltaStore for this job
 * @param {object} opts - Runtime options
 */
async function runJobCycle(watchConfig, client, store, opts) {
  const { log } = opts;
  const jobId = watchConfig.id;

  if (!client) {
    log(`[${jobId}] No client available — skipping cycle`);
    return;
  }

  const deltaUrl = buildDeltaUrl(client, watchConfig);
  const resourceKey = buildResourceKey(watchConfig);

  const result = await executeDeltaQuery(client, resourceKey, deltaUrl, store);

  if (result.isInitialSync) {
    log(`[${jobId}] Baseline: ${result.changed.length} items`);
    return;
  }

  if (result.changed.length === 0 && result.removed.length === 0) {
    return; // No changes
  }

  log(`[${jobId}] ${result.changed.length} changed, ${result.removed.length} removed`);

  // Evaluate rules against each changed item
  for (const item of result.changed) {
    const matchedRules = evaluateRules(item, watchConfig.resource, watchConfig.rules);

    for (const rule of matchedRules) {
      const eventData = watchConfig.resource === 'mail'
        ? normalizeMailEventData(item)
        : normalizeCalendarEventData(item);

      log(`[${jobId}] Rule "${rule.id}" matched`);

      await executeActions(rule.actions, eventData, {
        client,
        resourceType: watchConfig.resource,
        log,
      });
    }
  }
}

/**
 * Build the appropriate delta URL for a watch config entry.
 *
 * @param {object} client - GraphClient
 * @param {object} watchConfig - Watch config entry
 * @returns {string} Delta URL
 */
function buildDeltaUrl(client, watchConfig) {
  if (watchConfig.resource === 'mail') {
    return buildMailDeltaUrl(client, watchConfig.folder || 'Inbox');
  }
  return buildCalendarDeltaUrl(client);
}

/**
 * Build a unique resource key for delta token storage.
 *
 * @param {object} watchConfig - Watch config entry
 * @returns {string} Resource key
 */
function buildResourceKey(watchConfig) {
  if (watchConfig.resource === 'mail') {
    return `mail:${watchConfig.folder || 'Inbox'}`;
  }
  return 'calendar:rolling30d';
}

/**
 * Interruptible sleep — checks abort condition every second.
 *
 * @param {number} ms - Total sleep duration in milliseconds
 * @param {Function} shouldAbort - Returns true to cancel sleep early
 * @returns {Promise<void>}
 */
function interruptibleSleep(ms, shouldAbort) {
  return new Promise(resolve => {
    let elapsed = 0;
    const step = 1000;

    const tick = () => {
      if (shouldAbort() || elapsed >= ms) {
        resolve();
        return;
      }
      elapsed += step;
      setTimeout(tick, step);
    };

    setTimeout(tick, Math.min(step, ms));
  });
}
