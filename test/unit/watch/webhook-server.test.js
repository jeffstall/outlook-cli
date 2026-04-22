/**
 * Webhook server — push notification receiver for Microsoft Graph.
 *
 * PURPOSE
 *   Validates the HTTP server that receives real-time change notifications
 *   from Microsoft Graph subscriptions. This is the inbound half of the
 *   webhook flow: Graph POSTs notifications here when mailbox events occur.
 *
 * WHAT'S TESTED
 *   - Server startup: random port binding, explicit port option, and
 *     clientState generation (32 random bytes → 64-char hex string)
 *   - Validation handshake: Graph sends GET ?validationToken=… during
 *     subscription creation; server must echo the token as text/plain 200
 *   - Notification delivery: POST /webhook with matching clientState
 *     triggers the onNotification callback for each notification in the
 *     batch (Graph may bundle multiple notifications in one POST)
 *   - Security: notifications with a mismatched clientState are silently
 *     dropped — prevents spoofed or replayed notifications from being
 *     processed
 *   - Health check endpoint: GET /health → 200 {status:"ok"}
 *   - Unknown routes return 404; malformed JSON still returns 202
 *     (Graph expects quick acknowledgment; parse errors are logged
 *     internally rather than surfaced as HTTP errors)
 *   - Startup validation: onNotification callback is mandatory
 *
 * HOW TO DEBUG
 *   npx vitest run test/unit/watch/webhook-server.test.js
 *   Tests bind to 127.0.0.1 on ephemeral ports — no external network
 *   required. If a test hangs, the afterEach teardown may have failed to
 *   close the server; check for port conflicts.
 *
 * RELATED FILES
 *   - src/node/watch/webhook-server.js  (module under test)
 *   - src/node/watch/subscription.js    (creates Graph subscriptions
 *     whose notificationUrl points at this server)
 */

import { describe, it, expect, afterEach } from 'vitest';
import { createWebhookServer } from '../../../src/node/watch/webhook-server.js';

// ── Server Lifecycle ─────────────────────────────────────────────────

describe('webhook-server', () => {
  let server;

  afterEach(async () => {
    if (server) {
      await server.close();
      server = null;
    }
  });

  // WHY: The server must bind to an available port automatically so
  // multiple watch instances (or tests) can run without port conflicts.
  // Also verifies clientState is 64 hex chars (32 bytes), which Graph
  // uses to authenticate notifications back to us.
  it('should start on a random port', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    expect(server.port).toBeGreaterThan(0);
    expect(server.clientState).toBeTruthy();
    expect(server.clientState.length).toBe(64); // 32 bytes hex
  });

  // WHY: Ensures the explicit port option is wired through to the HTTP
  // server. Uses port 0 here for test safety, but exercises the code path
  // that reads the port config.
  it('should start on a specified port', async () => {
    server = await createWebhookServer({
      port: 0, // Use 0 for tests, but validates the option path
      onNotification: () => {},
    });

    expect(server.port).toBeGreaterThan(0);
  });

  // ── Validation Handshake ──────────────────────────────────────────

  // WHY: When creating a subscription, Graph sends a GET with
  // ?validationToken=<opaque>. The server MUST echo the token back as
  // text/plain 200 or Graph rejects the subscription. This is a
  // mandatory part of the Graph webhook protocol.
  it('should respond to validation token requests', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const token = 'test-validation-token-123';
    const response = await fetch(
      `http://127.0.0.1:${server.port}/?validationToken=${encodeURIComponent(token)}`,
    );

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('text/plain');
    const body = await response.text();
    expect(body).toBe(token);
  });

  // ── Notification Delivery ─────────────────────────────────────────

  // WHY: Core happy-path — a POST with a valid clientState must invoke
  // the onNotification callback with the notification payload. Without
  // this, the entire watch pipeline is broken.
  it('should deliver notifications with valid clientState', async () => {
    const received = [];
    server = await createWebhookServer({
      onNotification: (n) => received.push(n),
    });

    const payload = {
      value: [
        {
          subscriptionId: 'sub-123',
          changeType: 'created',
          resource: 'me/messages/msg-456',
          clientState: server.clientState,
          resourceData: { id: 'msg-456' },
        },
      ],
    };

    const response = await fetch(`http://127.0.0.1:${server.port}/webhook`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });

    expect(response.status).toBe(202);

    // Give the event loop time to process
    await new Promise(resolve => setTimeout(resolve, 50));

    expect(received).toHaveLength(1);
    expect(received[0].changeType).toBe('created');
    expect(received[0].resource).toBe('me/messages/msg-456');
  });

  // ── Security ─────────────────────────────────────────────────────

  // WHY: clientState is the shared secret between us and Graph. If an
  // attacker sends a forged POST with an incorrect clientState, the
  // server must silently drop it — no callback, no error response that
  // would leak information to the attacker.
  it('should reject notifications with invalid clientState', async () => {
    const received = [];
    server = await createWebhookServer({
      onNotification: (n) => received.push(n),
    });

    const payload = {
      value: [
        {
          subscriptionId: 'sub-123',
          changeType: 'created',
          resource: 'me/messages/msg-456',
          clientState: 'wrong-secret',
          resourceData: { id: 'msg-456' },
        },
      ],
    };

    await fetch(`http://127.0.0.1:${server.port}/webhook`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });

    await new Promise(resolve => setTimeout(resolve, 50));

    expect(received).toHaveLength(0);
  });

  // ── Batch Delivery ───────────────────────────────────────────────

  // WHY: Graph batches multiple notifications into a single POST body.
  // The server must iterate the value[] array and invoke onNotification
  // once per entry. Failing to handle batches would silently drop
  // notifications when Graph coalesces rapid mailbox changes.
  it('should handle multiple notifications in a single POST', async () => {
    const received = [];
    server = await createWebhookServer({
      onNotification: (n) => received.push(n),
    });

    const payload = {
      value: [
        {
          changeType: 'created',
          resource: 'me/messages/msg-1',
          clientState: server.clientState,
        },
        {
          changeType: 'updated',
          resource: 'me/messages/msg-2',
          clientState: server.clientState,
        },
        {
          changeType: 'deleted',
          resource: 'me/messages/msg-3',
          clientState: server.clientState,
        },
      ],
    };

    await fetch(`http://127.0.0.1:${server.port}/webhook`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });

    await new Promise(resolve => setTimeout(resolve, 50));

    expect(received).toHaveLength(3);
    expect(received[0].changeType).toBe('created');
    expect(received[1].changeType).toBe('updated');
    expect(received[2].changeType).toBe('deleted');
  });

  // ── Health & Error Handling ───────────────────────────────────────

  // WHY: The /health endpoint lets monitoring tools (load balancers,
  // uptime checks) verify the server is alive without triggering
  // notification processing.
  it('should respond to health check', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const response = await fetch(`http://127.0.0.1:${server.port}/health`);
    expect(response.status).toBe(200);
    const body = await response.json();
    expect(body.status).toBe('ok');
  });

  // WHY: Unknown paths must return 404 to signal misconfigured
  // subscription URLs or scanners hitting the server.
  it('should return 404 for unknown paths', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const response = await fetch(`http://127.0.0.1:${server.port}/unknown`);
    expect(response.status).toBe(404);
  });

  // WHY: Graph expects a fast 2xx acknowledgment. If the body is
  // malformed JSON the server must still return 202 — otherwise Graph
  // retries the delivery repeatedly, potentially causing a retry storm.
  // Parse errors are logged internally for debugging.
  it('should handle malformed JSON gracefully', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const response = await fetch(`http://127.0.0.1:${server.port}/webhook`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: 'not-json{{{',
    });

    // Should still return 202 (Graph expects quick acknowledgment)
    expect(response.status).toBe(202);
  });

  // ── Startup Validation ───────────────────────────────────────────

  // WHY: Without a callback, notifications would be silently lost.
  // Failing fast at construction prevents hard-to-diagnose "server is
  // running but nothing happens" bugs.
  it('should require onNotification callback', async () => {
    await expect(createWebhookServer()).rejects.toThrow('onNotification callback is required');
  });
});
