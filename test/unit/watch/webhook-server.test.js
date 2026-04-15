/**
 * Tests for the webhook server that receives Microsoft Graph notifications.
 */

import { describe, it, expect, afterEach } from 'vitest';
import { createWebhookServer } from '../../../src/node/watch/webhook-server.js';

describe('webhook-server', () => {
  let server;

  afterEach(async () => {
    if (server) {
      await server.close();
      server = null;
    }
  });

  it('should start on a random port', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    expect(server.port).toBeGreaterThan(0);
    expect(server.clientState).toBeTruthy();
    expect(server.clientState.length).toBe(64); // 32 bytes hex
  });

  it('should start on a specified port', async () => {
    server = await createWebhookServer({
      port: 0, // Use 0 for tests, but validates the option path
      onNotification: () => {},
    });

    expect(server.port).toBeGreaterThan(0);
  });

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

  it('should respond to health check', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const response = await fetch(`http://127.0.0.1:${server.port}/health`);
    expect(response.status).toBe(200);
    const body = await response.json();
    expect(body.status).toBe('ok');
  });

  it('should return 404 for unknown paths', async () => {
    server = await createWebhookServer({
      onNotification: () => {},
    });

    const response = await fetch(`http://127.0.0.1:${server.port}/unknown`);
    expect(response.status).toBe(404);
  });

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

  it('should require onNotification callback', async () => {
    await expect(createWebhookServer()).rejects.toThrow('onNotification callback is required');
  });
});
