/**
 * Webhook-based watch mode — near-instant email notifications via Microsoft Graph.
 *
 * Instead of polling with delta queries every 30–60 seconds, this mode:
 *   1. Starts a local HTTP server to receive webhook notifications
 *   2. Opens a tunnel (cloudflared/ngrok/localtunnel) to expose it publicly
 *   3. Creates a Microsoft Graph subscription pointing to the tunnel URL
 *   4. Receives push notifications within ~1–5 seconds of changes
 *   5. Fetches full message/event details and emits events to stdout
 *
 * RELIABILITY:
 *   - Auto-renews Graph subscriptions before expiry (max ~3 days)
 *   - Runs periodic delta query reconciliation as a safety net for missed webhooks
 *   - Detects tunnel disconnects and warns the user
 *   - Cleans up (deletes subscription, stops tunnel) on Ctrl+C/SIGTERM
 *
 * ARCHITECTURE:
 *   ┌──────────────┐      ┌──────────────────┐      ┌──────────────────┐
 *   │ Microsoft    │      │  Tunnel           │      │  Local webhook   │
 *   │ Graph        │─────▶│  (cloudflared/    │─────▶│  server          │
 *   │ (push)       │      │   ngrok/lt)       │      │  (localhost:PORT) │
 *   └──────────────┘      └──────────────────┘      └────────┬─────────┘
 *                                                            │
 *                                                            ▼
 *                                                  ┌─────────────────────┐
 *                                                  │  Fetch full details  │
 *                                                  │  from Graph API      │
 *                                                  │  Emit to stdout      │
 *                                                  └─────────────────────┘
 */

import { createWebhookServer } from './webhook-server.js';
import { startTunnel } from './tunnel.js';
import {
  createSubscription,
  deleteSubscription,
  startRenewalTimer,
  buildMailResource,
  buildCalendarResource,
} from './subscription.js';
import {
  executeDeltaQuery,
  buildMailDeltaUrl,
  buildCalendarDeltaUrl,
  createDeltaStore,
} from '../graph/delta.js';
import { EVENT_TYPES, emitEvent } from './watcher.js';

// Reconciliation interval: run delta query every 5 minutes as safety net
const RECONCILIATION_INTERVAL_MS = 5 * 60 * 1000;

/**
 * Start webhook-based watching.
 *
 * @param {object} client - Authenticated GraphClient
 * @param {string} accountAlias - Account alias for delta token storage
 * @param {object} options - Watch configuration
 */
export async function startWebhookWatcher(client, accountAlias, options = {}) {
  const watchMail = options.mail !== false;
  const watchCalendar = options.calendar !== false;
  const folder = options.folder || 'Inbox';
  const format = options.format || 'text';
  const heartbeat = options.heartbeat || false;
  const heartbeatInterval = Math.max(60, options.heartbeatInterval || 300);
  const tunnelType = options.tunnel || 'cloudflared';
  const webhookPort = options.webhookPort || 0;

  let running = true;
  let webhookServer = null;
  let tunnel = null;
  const subscriptions = [];
  const renewalTimers = [];
  let reconciliationTimer = null;
  const store = createDeltaStore(accountAlias);

  // ── Graceful shutdown ──────────────────────────────────────────────────
  const cleanup = async () => {
    running = false;

    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: 'Webhook watcher shutting down...',
    });

    // Stop renewal timers
    for (const timer of renewalTimers) {
      timer.stop();
    }

    // Clear reconciliation timer
    if (reconciliationTimer) {
      clearInterval(reconciliationTimer);
    }

    // Delete Graph subscriptions (best-effort)
    for (const sub of subscriptions) {
      await deleteSubscription(client, sub.id);
    }

    // Stop tunnel
    if (tunnel) {
      tunnel.close();
    }

    // Stop webhook server
    if (webhookServer) {
      await webhookServer.close();
    }
  };

  const handleShutdown = () => {
    cleanup().catch(() => {}).finally(() => process.exit(0));
  };

  process.on('SIGINT', handleShutdown);
  process.on('SIGTERM', handleShutdown);

  try {
    // ── Step 1: Start local webhook server ──────────────────────────────
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: 'Starting webhook server...',
    });

    webhookServer = await createWebhookServer({
      port: webhookPort,
      onNotification: (notification) => {
        handleNotification(client, notification, format);
      },
    });

    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Webhook server listening on port ${webhookServer.port}`,
    });

    // ── Step 2: Start tunnel ────────────────────────────────────────────
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Starting ${tunnelType} tunnel...`,
    });

    tunnel = await startTunnel({
      port: webhookServer.port,
      type: tunnelType,
    });

    const notificationUrl = `${tunnel.url}/webhook`;
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Tunnel active: ${tunnel.url}`,
    });

    // ── Step 3: Initial delta sync (establish baseline) ─────────────────
    if (watchMail) {
      await doSilentDeltaSync(client, store, folder, 'mail');
    }
    if (watchCalendar) {
      await doSilentDeltaSync(client, store, folder, 'calendar');
    }

    // ── Step 4: Create Graph subscriptions ──────────────────────────────
    if (watchMail) {
      const resource = buildMailResource(client, folder);
      const sub = await createSubscription(client, {
        resource,
        changeType: 'created,updated,deleted',
        notificationUrl,
        clientState: webhookServer.clientState,
      });
      subscriptions.push(sub);

      const timer = startRenewalTimer(client, sub, (err) => {
        emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
          message: `Mail subscription renewal failed: ${err.message}`,
          error: true,
        });
      });
      renewalTimers.push(timer);

      emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
        message: `Mail subscription active (expires: ${sub.expirationDateTime})`,
      });
    }

    if (watchCalendar) {
      const resource = buildCalendarResource(client);
      const sub = await createSubscription(client, {
        resource,
        changeType: 'created,updated,deleted',
        notificationUrl,
        clientState: webhookServer.clientState,
      });
      subscriptions.push(sub);

      const timer = startRenewalTimer(client, sub, (err) => {
        emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
          message: `Calendar subscription renewal failed: ${err.message}`,
          error: true,
        });
      });
      renewalTimers.push(timer);

      emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
        message: `Calendar subscription active (expires: ${sub.expirationDateTime})`,
      });
    }

    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: 'Webhook mode active — listening for real-time notifications',
      account: accountAlias,
      mode: 'webhook',
      tunnel: tunnelType,
      watching: {
        mail: watchMail ? folder : false,
        calendar: watchCalendar,
      },
    });

    // ── Step 5: Start delta reconciliation (safety net) ──────────────────
    reconciliationTimer = setInterval(async () => {
      if (!running) return;
      try {
        if (watchMail) {
          await doReconciliationSync(client, store, folder, format);
        }
      } catch (err) {
        emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
          message: `Reconciliation sync error: ${err.message}`,
          error: true,
        });
      }
    }, RECONCILIATION_INTERVAL_MS);
    reconciliationTimer.unref();

    // ── Step 6: Heartbeat loop ──────────────────────────────────────────
    let lastHeartbeat = Date.now();
    while (running) {
      await new Promise(resolve => setTimeout(resolve, 5000));

      if (heartbeat && (Date.now() - lastHeartbeat) >= heartbeatInterval * 1000) {
        emitEvent(format, EVENT_TYPES.HEARTBEAT, {
          mode: 'webhook',
          timestamp: new Date().toISOString(),
        });
        lastHeartbeat = Date.now();
      }
    }
  } catch (err) {
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Webhook watcher error: ${err.message}`,
      error: true,
    });
    await cleanup();
    throw err;
  } finally {
    process.removeListener('SIGINT', handleShutdown);
    process.removeListener('SIGTERM', handleShutdown);
  }
}

/**
 * Handle an incoming webhook notification from Microsoft Graph.
 *
 * Notifications contain minimal data (resource IDs). We fetch full details
 * from the Graph API before emitting events.
 */
async function handleNotification(client, notification, format) {
  const { resource, changeType } = notification;

  try {
    if (changeType === 'deleted') {
      // Deleted items — we only get the resource ID
      const resourceId = notification.resourceData?.id || 'unknown';
      const isCalendar = resource?.includes('/events');
      const type = isCalendar ? EVENT_TYPES.CALENDAR_REMOVED : EVENT_TYPES.MAIL_REMOVED;
      emitEvent(format, type, { id: resourceId, reason: 'deleted' });
      return;
    }

    // Fetch full details for created/updated items
    if (resource) {
      const data = await client.request('GET', `/${resource}`);

      if (resource.includes('/messages')) {
        emitEvent(format, EVENT_TYPES.MAIL_CHANGED, {
          id: data.id,
          subject: data.subject,
          from: data.from?.emailAddress?.address || 'unknown',
          receivedDateTime: data.receivedDateTime,
          isRead: data.isRead,
          bodyPreview: data.bodyPreview?.substring(0, 200),
          importance: data.importance,
          hasAttachments: data.hasAttachments,
        });
      } else if (resource.includes('/events')) {
        emitEvent(format, EVENT_TYPES.CALENDAR_CHANGED, {
          id: data.id,
          subject: data.subject,
          start: data.start,
          end: data.end,
          location: data.location?.displayName,
          organizer: data.organizer?.emailAddress?.address,
          isAllDay: data.isAllDay,
          isCancelled: data.isCancelled,
        });
      }
    }
  } catch (err) {
    emitEvent(format, EVENT_TYPES.SYNC_STATUS, {
      message: `Failed to process notification: ${err.message}`,
      error: true,
    });
  }
}

/**
 * Run a silent delta sync to establish baseline (no events emitted).
 */
async function doSilentDeltaSync(client, store, folder, resourceType) {
  const resourceKey = resourceType === 'mail' ? `mail:${folder}` : 'calendar:rolling30d';
  const deltaUrl = resourceType === 'mail'
    ? buildMailDeltaUrl(client, folder)
    : buildCalendarDeltaUrl(client);

  await executeDeltaQuery(client, resourceKey, deltaUrl, store);
}

/**
 * Run a reconciliation delta sync (safety net for missed webhook notifications).
 * Emits events for any changes found.
 */
async function doReconciliationSync(client, store, folder, format) {
  const resourceKey = `mail:${folder}`;
  const deltaUrl = buildMailDeltaUrl(client, folder);

  const result = await executeDeltaQuery(client, resourceKey, deltaUrl, store);

  if (result.isInitialSync) return;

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
      source: 'reconciliation',
    });
  }

  for (const msg of result.removed) {
    emitEvent(format, EVENT_TYPES.MAIL_REMOVED, {
      id: msg.id,
      reason: msg.reason,
      source: 'reconciliation',
    });
  }
}
