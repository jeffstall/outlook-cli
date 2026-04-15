/**
 * Local HTTP server for receiving Microsoft Graph webhook notifications.
 *
 * When Microsoft Graph detects a change (new email, calendar update), it POSTs
 * a notification to our public URL (provided by a tunnel). This server handles:
 *
 *   1. Subscription validation: Graph sends a GET/POST with ?validationToken=...
 *      during subscription creation. We echo the token back as plain text.
 *
 *   2. Notification delivery: Graph POSTs JSON with changed resource IDs.
 *      We validate the clientState secret, then emit the notification.
 *
 * SECURITY:
 *   - clientState: A random secret set when creating the subscription. Graph
 *     includes it in every notification. We reject notifications without it.
 *   - The tunnel URL is ephemeral and random (e.g., abc123.trycloudflare.com).
 *   - The server binds to localhost only — not exposed directly to the network.
 */

import { createServer } from 'node:http';
import { randomBytes } from 'node:crypto';

/**
 * Create and start a local webhook server.
 *
 * @param {object} options
 * @param {number} [options.port=0] - Port to listen on (0 = random available port)
 * @param {function} options.onNotification - Called with each notification payload
 * @returns {{ server, port, clientState, close }} Server handle and metadata
 */
export async function createWebhookServer(options = {}) {
  const port = options.port || 0;
  const onNotification = options.onNotification;
  const clientState = randomBytes(32).toString('hex');

  if (!onNotification) {
    throw new Error('onNotification callback is required');
  }

  const server = createServer((req, res) => {
    // ── Subscription validation ──────────────────────────────────────────
    // Microsoft Graph sends validationToken as a query parameter during
    // subscription creation. We must echo it back as text/plain within 10s.
    const url = new URL(req.url, `http://localhost`);
    const validationToken = url.searchParams.get('validationToken');

    if (validationToken) {
      res.writeHead(200, { 'Content-Type': 'text/plain' });
      res.end(validationToken);
      return;
    }

    // ── Notification delivery ────────────────────────────────────────────
    if (req.method === 'POST') {
      let body = '';
      req.on('data', chunk => { body += chunk; });
      req.on('end', () => {
        // Respond immediately — Graph expects 202 within 3 seconds
        res.writeHead(202);
        res.end();

        try {
          const payload = JSON.parse(body);
          const notifications = payload.value || [];

          for (const notification of notifications) {
            // Validate clientState to prevent spoofed notifications
            if (notification.clientState !== clientState) {
              continue;
            }
            onNotification(notification);
          }
        } catch {
          // Malformed payload — ignore silently
        }
      });
      return;
    }

    // ── Health check ─────────────────────────────────────────────────────
    if (req.method === 'GET' && url.pathname === '/health') {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ status: 'ok' }));
      return;
    }

    // All other requests
    res.writeHead(404);
    res.end();
  });

  // Start listening
  const actualPort = await new Promise((resolve, reject) => {
    server.listen(port, '127.0.0.1', () => {
      resolve(server.address().port);
    });
    server.on('error', reject);
  });

  const close = async () => {
    return new Promise((resolve) => {
      if (server.closeAllConnections) {
        server.closeAllConnections();
      }
      server.close(() => resolve());
    });
  };

  return {
    server,
    port: actualPort,
    clientState,
    close,
  };
}
