/**
 * Watch orchestrator — runs continuous delta sync loops for mail and calendar.
 *
 * ARCHITECTURE:
 *   The watcher is a long-running foreground process that periodically calls
 *   Microsoft Graph delta queries and emits events when changes are detected.
 *   This is the CLI equivalent of "background sync" in mobile Outlook.
 *
 *   ┌─────────────────────────────────────────────────────┐
 *   │  Watcher (this module)                              │
 *   │                                                     │
 *   │  ┌─────────────┐    ┌──────────────┐               │
 *   │  │ Mail Loop    │    │ Calendar Loop│               │
 *   │  │ (delta sync) │    │ (delta sync) │               │
 *   │  │ every N sec  │    │ every N sec  │               │
 *   │  └──────┬───────┘    └──────┬───────┘               │
 *   │         │                   │                       │
 *   │         ▼                   ▼                       │
 *   │  ┌──────────────────────────────────┐               │
 *   │  │       Event Emitter              │               │
 *   │  │  → stdout (text or JSONL)        │               │
 *   │  │  → file (--output)               │               │
 *   │  └──────────────────────────────────┘               │
 *   └─────────────────────────────────────────────────────┘
 *
 * WHY DELTA QUERIES AND NOT WEBHOOKS:
 *   Microsoft Graph webhooks require a publicly-reachable HTTPS endpoint for
 *   push notifications. A CLI tool on a developer machine or a NanoClaw container
 *   can't expose one. Delta queries are the official "pull-based" alternative:
 *   each call returns only what changed since the last sync, making even frequent
 *   polling (30–60s) efficient — typically returning empty responses.
 *
 * OUTPUT MODES:
 *   - text (default): Human-readable event notifications with timestamps
 *   - jsonl: One JSON object per line per event — designed for piping to agents.
 *     Each line is a self-contained event object that an AI agent can parse.
 *
 * DELTA TOKEN PERSISTENCE:
 *   Delta tokens are stored in ~/.outlook-cli/delta-{alias}.json. This means:
 *   - Stopping and restarting the watcher picks up where it left off
 *   - Only truly new items since the last run are reported
 *   - If the token expires (~30 days), automatic fallback to full re-sync
 *
 * GRACEFUL SHUTDOWN:
 *   The watcher listens for SIGINT (Ctrl+C) and SIGTERM, completes any
 *   in-progress delta query, then exits cleanly. This prevents partial
 *   delta token writes.
 */

import {
  executeDeltaQuery,
  buildMailDeltaUrl,
  buildCalendarDeltaUrl,
  createDeltaStore,
} from '../graph/delta.js';

/**
 * Event types emitted by the watcher.
 * These map to the JSON event objects written to stdout in JSONL mode.
 */
const EVENT_TYPES = {
  MAIL_CHANGED: 'mail.changed',      // New or modified message
  MAIL_REMOVED: 'mail.removed',      // Deleted message
  CALENDAR_CHANGED: 'calendar.changed', // New or modified event
  CALENDAR_REMOVED: 'calendar.removed', // Deleted event
  SYNC_STATUS: 'sync.status',        // Informational (initial sync complete, error, etc.)
  HEARTBEAT: 'heartbeat',            // Periodic liveness signal
};

/**
 * Start the watch loop.
 *
 * This is the main entry point called by the CLI `watch` command.
 * It runs until the process is killed or an unrecoverable error occurs.
 *
 * @param {object} client - Authenticated GraphClient from graph/client.js
 * @param {string} accountAlias - Account alias for delta token storage
 * @param {object} options - Watch configuration
 * @param {number} options.interval - Seconds between polls (default: 60, min: 30)
 * @param {boolean} options.mail - Watch mail changes (default: true)
 * @param {boolean} options.calendar - Watch calendar changes (default: true)
 * @param {string} options.folder - Mail folder to watch (default: "Inbox")
 * @param {string} options.format - Output format: "text" or "jsonl"
 * @param {boolean} options.heartbeat - Emit periodic heartbeat events (default: false)
 * @param {number} options.heartbeatInterval - Heartbeat interval in seconds (default: 300)
 * @param {AbortSignal} [options.signal] - AbortSignal for graceful shutdown
 */
export async function startWatcher(client, accountAlias, options = {}) {
  const interval = options.interval || 60;  // CLI layer enforces minimum (30s)
  const watchMail = options.mail !== false;               // Default: watch mail
  const watchCalendar = options.calendar !== false;        // Default: watch calendar
  const folder = options.folder || 'Inbox';
  const format = options.format || 'text';
  const heartbeat = options.heartbeat || false;
  const heartbeatInterval = Math.max(60, options.heartbeatInterval || 300);

  const store = createDeltaStore(accountAlias);
  let running = true;
  let syncCount = 0;

  // Handle graceful shutdown via AbortSignal or process signals
  const handleShutdown = () => {
    running = false;
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: 'Watcher shutting down...',
      syncCount,
    });
  };

  if (options.signal) {
    options.signal.addEventListener('abort', handleShutdown, { once: true });
  }
  process.on('SIGINT', handleShutdown);
  process.on('SIGTERM', handleShutdown);

  // Emit startup banner
  emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
    message: 'Watch started',
    account: accountAlias,
    watching: {
      mail: watchMail ? folder : false,
      calendar: watchCalendar,
    },
    interval: `${interval}s`,
  });

  // ── Initial sync ──────────────────────────────────────────────────────
  // First delta call returns ALL existing items. We don't emit events for
  // these (it would flood the output with hundreds of "new" messages).
  // Instead, we do a silent initial sync to establish the baseline.

  if (watchMail) {
    await doMailSync(client, store, folder, format, /* suppressEvents: */ true);
  }
  if (watchCalendar) {
    await doCalendarSync(client, store, format, /* suppressEvents: */ true);
  }

  emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
    message: 'Initial sync complete. Watching for changes...',
  });

  // ── Watch loop ────────────────────────────────────────────────────────
  // On each iteration:
  //   1. Wait for the configured interval
  //   2. Run delta queries for mail and/or calendar
  //   3. Emit events for any changes detected
  //   4. Repeat until shutdown

  let lastHeartbeat = Date.now();

  while (running) {
    // Wait for the poll interval (or until shutdown signal)
    await interruptibleSleep(interval * 1000, () => !running);

    if (!running) break;

    syncCount++;

    try {
      if (watchMail) {
        await doMailSync(client, store, folder, format, false);
      }
    } catch (err) {
      emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
        message: `Mail sync error: ${err.message}`,
        error: true,
      });
    }

    try {
      if (watchCalendar) {
        await doCalendarSync(client, store, format, false);
      }
    } catch (err) {
      emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
        message: `Calendar sync error: ${err.message}`,
        error: true,
      });
    }

    // Heartbeat: periodic liveness signal so agents know the watcher is alive
    if (heartbeat && (Date.now() - lastHeartbeat) >= heartbeatInterval * 1000) {
      emitEvent(format, EVENT_TYPES.HEARTBEAT, {
        syncCount,
        timestamp: new Date().toISOString(),
      });
      lastHeartbeat = Date.now();
    }
  }

  // Clean up signal handlers
  process.removeListener('SIGINT', handleShutdown);
  process.removeListener('SIGTERM', handleShutdown);
}

/**
 * Run a mail delta sync and emit events for changes.
 *
 * @param {object} client - GraphClient
 * @param {object} store - DeltaStore
 * @param {string} folder - Mail folder name
 * @param {string} format - Output format (text/jsonl)
 * @param {boolean} suppressEvents - If true, don't emit events (initial sync)
 */
async function doMailSync(client, store, folder, format, suppressEvents) {
  const resourceKey = `mail:${folder}`;
  const deltaUrl = buildMailDeltaUrl(client, folder);

  const result = await executeDeltaQuery(client, resourceKey, deltaUrl, store);

  // On initial sync, we just establish the baseline — no events emitted.
  // This prevents flooding with hundreds of "new message" events for
  // messages that were already in the inbox before the watcher started.
  if (suppressEvents || result.isInitialSync) {
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Mail baseline: ${result.changed.length} messages in ${folder}`,
    });
    return;
  }

  // Emit events for each changed (new/modified) message
  for (const msg of result.changed) {
    emitEvent(format, EVENT_TYPES.MAIL_CHANGED, {
      id: msg.id,
      subject: msg.subject,
      from: msg.from?.emailAddress?.address || 'unknown',
      receivedDateTime: msg.receivedDateTime,
      isRead: msg.isRead,
      bodyPreview: msg.bodyPreview?.substring(0, 200),
      importance: msg.importance,
      hasAttachments: msg.hasAttachments,
    });
  }

  // Emit events for each removed message
  for (const msg of result.removed) {
    emitEvent(format, EVENT_TYPES.MAIL_REMOVED, {
      id: msg.id,
      reason: msg.reason,
    });
  }
}

/**
 * Run a calendar delta sync and emit events for changes.
 *
 * Calendar delta watches a rolling 30-day window from "now".
 * The window is set on the initial sync and baked into the delta token.
 */
async function doCalendarSync(client, store, format, suppressEvents) {
  const resourceKey = 'calendar:rolling30d';
  const deltaUrl = buildCalendarDeltaUrl(client);

  const result = await executeDeltaQuery(client, resourceKey, deltaUrl, store);

  if (suppressEvents || result.isInitialSync) {
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Calendar baseline: ${result.changed.length} events in next 30 days`,
    });
    return;
  }

  for (const evt of result.changed) {
    emitEvent(format, EVENT_TYPES.CALENDAR_CHANGED, {
      id: evt.id,
      subject: evt.subject,
      start: evt.start,
      end: evt.end,
      location: evt.location?.displayName,
      organizer: evt.organizer?.emailAddress?.address,
      isAllDay: evt.isAllDay,
      isCancelled: evt.isCancelled,
    });
  }

  for (const evt of result.removed) {
    emitEvent(format, EVENT_TYPES.CALENDAR_REMOVED, {
      id: evt.id,
      reason: evt.reason,
    });
  }
}

/**
 * Emit an event to stdout.
 *
 * FORMAT: "text" — human-readable, colored output:
 *   [14:32:05] 📧 New mail from alice@example.com: "Meeting notes"
 *
 * FORMAT: "jsonl" — one JSON object per line, designed for piping:
 *   {"type":"mail.changed","timestamp":"2024-...","data":{...}}
 *
 * Each JSONL line is a self-contained event. An AI agent reads lines from
 * stdout, parses each as JSON, and reacts accordingly.
 */
function emitEvent(format, type, data) {
  const timestamp = new Date().toISOString();

  if (format === 'jsonl') {
    // JSONL: one valid JSON object per line, no extra whitespace
    const event = { type, timestamp, data };
    process.stdout.write(JSON.stringify(event) + '\n');
    return;
  }

  // Text format: human-readable with icons and timestamps
  const time = new Date().toLocaleTimeString();

  switch (type) {
    case EVENT_TYPES.MAIL_CHANGED:
      console.log(`[${time}] 📧 Mail from ${data.from}: "${data.subject}"${data.isRead ? '' : ' (unread)'}`);
      if (data.bodyPreview) {
        console.log(`         ${data.bodyPreview.substring(0, 80)}...`);
      }
      break;

    case EVENT_TYPES.MAIL_REMOVED:
      console.log(`[${time}] 🗑️  Mail removed: ${data.id}`);
      break;

    case EVENT_TYPES.CALENDAR_CHANGED: {
      const start = data.start?.dateTime ? new Date(data.start.dateTime).toLocaleString() : 'TBD';
      console.log(`[${time}] 📅 Calendar: "${data.subject}" at ${start}`);
      if (data.location) {
        console.log(`         📍 ${data.location}`);
      }
      break;
    }

    case EVENT_TYPES.CALENDAR_REMOVED:
      console.log(`[${time}] ❌ Calendar event removed: ${data.id}`);
      break;

    case EVENT_TYPES.SYNC_STATUS:
      if (data.error) {
        console.log(`[${time}] ⚠️  ${data.message}`);
      } else {
        console.log(`[${time}] ℹ️  ${data.message}`);
      }
      break;

    case EVENT_TYPES.HEARTBEAT:
      console.log(`[${time}] 💓 Heartbeat — ${data.syncCount} sync cycles completed`);
      break;

    default:
      console.log(`[${time}] ${JSON.stringify(data)}`);
  }
}

/**
 * Sleep that can be interrupted by a condition check.
 *
 * Instead of sleeping for the full interval and then checking the shutdown
 * flag, this wakes up every second to check. This makes Ctrl+C responsive
 * (max 1s delay) instead of waiting up to 60s for the next poll cycle.
 */
function interruptibleSleep(ms, shouldAbort) {
  return new Promise(resolve => {
    let elapsed = 0;
    const step = 1000; // Check every 1 second

    const tick = () => {
      if (shouldAbort() || elapsed >= ms) {
        resolve();
        return;
      }
      elapsed += step;
      setTimeout(tick, step);
    };

    setTimeout(tick, step);
  });
}
