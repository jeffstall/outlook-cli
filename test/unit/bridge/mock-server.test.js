/**
 * Tests for the mock bridge server and bridge client HTTP communication.
 *
 * WHY THESE TESTS EXIST:
 *   The BridgeMailProvider (C#) sends HTTP requests to the bridge server.
 *   These tests verify the HTTP communication works end-to-end by running
 *   a lightweight mock bridge server in Node.js and making requests to it.
 *   This catches HTTP client bugs (URL encoding, header format, JSON parsing)
 *   without needing Outlook COM installed.
 *
 * WHY A MOCK SERVER (not just mock fetch):
 *   Mock fetch doesn't test real HTTP — header serialization, URL encoding,
 *   content-type handling, and status code interpretation are all bypassed.
 *   A real HTTP server (localhost only, ephemeral port) tests the full stack.
 *   This is the closest we can get to testing the bridge without Outlook.
 *
 * WHAT'S TESTED:
 *   - Mock bridge server starts and stops cleanly
 *   - HMAC auth header verification on the server side
 *   - Mail list/read/search endpoint routing
 *   - Calendar event endpoint routing
 *   - Contacts search endpoint routing
 *   - Read-only mode blocks write operations
 *   - Error responses for missing/invalid auth
 *
 * Related:
 *   - src/bridge/Program.cs (real bridge HTTP endpoints)
 *   - src/dotnet/Providers/BridgeMailProvider.cs (C# HTTP client)
 */

import { describe, it, expect, beforeAll, afterAll } from 'vitest';
import { createServer } from 'node:http';
import { createHmac, randomBytes } from 'node:crypto';

// ── Mock Bridge Server ──────────────────────────────────────────────────

const MOCK_SECRET = 'test-mock-bridge-secret';

/**
 * Create a lightweight mock bridge server that simulates the COM Bridge HTTP API.
 *
 * WHY NOT THE REAL BRIDGE: The real bridge requires Windows, Outlook Desktop, and
 * COM interop. This mock returns canned responses with the correct JSON shape,
 * allowing us to test HTTP client behavior on any platform.
 */
function createMockBridge(options = {}) {
  const { secret = MOCK_SECRET, readOnly = false } = options;

  const server = createServer((req, res) => {
    const url = new URL(req.url, `http://localhost`);
    const method = req.method;
    const path = url.pathname;

    // ── Auth check ──────────────────────────────────────────────
    if (path !== '/health' && secret) {
      const authHeader = req.headers['x-bridge-auth'];
      if (!authHeader) {
        res.writeHead(401, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: true, code: 'AUTH_FAILED', message: 'Missing X-Bridge-Auth header' }));
        return;
      }

      // Parse and verify HMAC
      const parts = {};
      for (const part of authHeader.split(',')) {
        const [key, ...rest] = part.split('=');
        parts[key.trim()] = rest.join('=').trim();
      }

      if (!parts.hmac || !parts.ts || !parts.nonce) {
        res.writeHead(401, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: true, code: 'AUTH_FAILED', message: 'Malformed auth header' }));
        return;
      }

      const message = `${method}|${path}|${parts.ts}|${parts.nonce}`;
      const expectedHmac = createHmac('sha256', secret).update(message).digest('base64');
      if (parts.hmac !== expectedHmac) {
        res.writeHead(401, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify({ error: true, code: 'AUTH_FAILED', message: 'HMAC verification failed' }));
        return;
      }
    }

    // ── Read-only enforcement ───────────────────────────────────
    if (readOnly && method !== 'GET') {
      res.writeHead(403, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: true, code: 'READ_ONLY', message: 'Bridge is in read-only mode' }));
      return;
    }

    // ── Route handling ──────────────────────────────────────────
    res.setHeader('Content-Type', 'application/json');

    // Health
    if (path === '/health') {
      res.writeHead(200);
      res.end(JSON.stringify({ status: 'healthy', outlook: 'connected', mode: readOnly ? 'read-only' : 'full' }));
      return;
    }

    // Mail list
    if (path === '/api/mail/list' && method === 'GET') {
      const folder = url.searchParams.get('folder') || 'Inbox';
      const top = parseInt(url.searchParams.get('top') || '25');
      res.writeHead(200);
      res.end(JSON.stringify({
        value: [
          {
            id: 'ENTRY001',
            subject: `Mock email from ${folder}`,
            receivedDateTime: new Date().toISOString(),
            isRead: false,
            from: { emailAddress: { name: 'Test User', address: 'test@contoso.com' } },
            bodyPreview: 'This is a mock email from the bridge',
            hasAttachments: false,
            importance: 'normal',
            flag: { flagStatus: 'notFlagged' }
          }
        ],
        hasMore: false
      }));
      return;
    }

    // Mail folders — WHY before single message: path /api/mail/folders matches
    // the generic /api/mail/[^/]+ pattern. Must check explicit paths first.
    if (path === '/api/mail/folders' && method === 'GET') {
      res.writeHead(200);
      res.end(JSON.stringify([
        { id: 'FOLDER001', displayName: 'Inbox', totalItemCount: 42, unreadItemCount: 5 },
        { id: 'FOLDER002', displayName: 'Sent Items', totalItemCount: 100, unreadItemCount: 0 },
        { id: 'FOLDER003', displayName: 'Drafts', totalItemCount: 3, unreadItemCount: 0 }
      ]));
      return;
    }

    // Mail search
    if (path === '/api/mail/search' && method === 'GET') {
      res.writeHead(200);
      res.end(JSON.stringify({
        value: [
          {
            id: 'SEARCH001',
            subject: `Search result for: ${url.searchParams.get('query')}`,
            receivedDateTime: new Date().toISOString(),
            isRead: true,
            from: { emailAddress: { name: 'Found User', address: 'found@contoso.com' } },
            bodyPreview: 'Search result preview',
            hasAttachments: false,
            importance: 'normal',
            flag: { flagStatus: 'notFlagged' }
          }
        ],
        hasMore: false
      }));
      return;
    }

    // Draft creation — WHY before single message: POST to /api/mail/draft
    // would match /api/mail/[^/]+ if not checked first.
    if (path === '/api/mail/draft' && method === 'POST') {
      let body = '';
      req.on('data', chunk => body += chunk);
      req.on('end', () => {
        const data = JSON.parse(body);
        res.writeHead(200);
        res.end(JSON.stringify({
          id: 'DRAFT001',
          subject: data.subject || '',
          receivedDateTime: new Date().toISOString(),
          isRead: true,
          from: { emailAddress: { name: 'Me', address: 'me@contoso.com' } },
          bodyPreview: (data.body || '').substring(0, 200),
          hasAttachments: false,
          importance: 'normal',
          flag: { flagStatus: 'notFlagged' }
        }));
      });
      return;
    }

    // Send draft
    if (path.match(/^\/api\/mail\/[^/]+\/send$/) && method === 'POST') {
      const id = path.split('/')[3];
      res.writeHead(200);
      res.end(JSON.stringify({ success: true, id }));
      return;
    }

    // Mail read (single message) — MUST be after folders, search, draft
    if (path.match(/^\/api\/mail\/[^/]+$/) && method === 'GET') {
      const id = path.split('/').pop();
      res.writeHead(200);
      res.end(JSON.stringify({
        id,
        subject: 'Mock email detail',
        receivedDateTime: new Date().toISOString(),
        isRead: true,
        from: { emailAddress: { name: 'Sender', address: 'sender@contoso.com' } },
        body: { contentType: 'text', content: 'Full body content of the mock email.' },
        bodyPreview: 'Full body content of the mock email.',
        hasAttachments: false,
        importance: 'normal',
        flag: { flagStatus: 'notFlagged' }
      }));
      return;
    }

    // Calendar events
    if (path === '/api/calendar/events' && method === 'GET') {
      res.writeHead(200);
      res.end(JSON.stringify({
        value: [
          {
            id: 'EVENT001',
            subject: 'Mock Meeting',
            start: { dateTime: new Date().toISOString(), timeZone: 'Pacific Standard Time' },
            end: { dateTime: new Date(Date.now() + 3600000).toISOString(), timeZone: 'Pacific Standard Time' },
            isAllDay: false,
            location: { displayName: 'Room A' },
            organizer: { emailAddress: { name: 'Organizer' } }
          }
        ]
      }));
      return;
    }

    // Contacts search
    if (path === '/api/contacts/search' && method === 'GET') {
      res.writeHead(200);
      res.end(JSON.stringify([
        {
          id: 'CONTACT001',
          displayName: 'Mock Contact',
          givenName: 'Mock',
          surname: 'Contact',
          emailAddresses: [{ address: 'mock@contoso.com', name: 'Mock Contact' }],
          phones: [{ number: '+1-555-0100', type: 'business' }]
        }
      ]));
      return;
    }

    // Delete message
    if (path.match(/^\/api\/mail\/[^/]+$/) && method === 'DELETE') {
      const id = path.split('/').pop();
      res.writeHead(200);
      res.end(JSON.stringify({ success: true, id }));
      return;
    }

    // 404 for unknown routes
    res.writeHead(404);
    res.end(JSON.stringify({ error: true, code: 'NOT_FOUND', message: `Unknown endpoint: ${method} ${path}` }));
  });

  return server;
}

/**
 * Helper to make authenticated HTTP requests to the mock bridge.
 */
async function bridgeRequest(baseUrl, method, path, secret, body = null) {
  const ts = Math.floor(Date.now() / 1000).toString();
  const nonce = randomBytes(16).toString('hex');
  const message = `${method}|${path}|${ts}|${nonce}`;
  const hmac = createHmac('sha256', secret).update(message).digest('base64');
  const authHeader = `hmac=${hmac},ts=${ts},nonce=${nonce}`;

  const options = {
    method,
    headers: {
      'X-Bridge-Auth': authHeader,
      'Content-Type': 'application/json'
    }
  };

  if (body) {
    options.body = JSON.stringify(body);
  }

  const response = await fetch(`${baseUrl}${path}`, options);
  const text = await response.text();
  return {
    status: response.status,
    data: text ? JSON.parse(text) : null
  };
}

// ── Tests ───────────────────────────────────────────────────────────────

describe('Mock Bridge Server', () => {
  let server;
  let baseUrl;

  beforeAll(async () => {
    server = createMockBridge();
    await new Promise(resolve => {
      server.listen(0, '127.0.0.1', () => {
        const { port } = server.address();
        baseUrl = `http://127.0.0.1:${port}`;
        resolve();
      });
    });
  });

  afterAll(async () => {
    if (server) {
      await new Promise(resolve => server.close(resolve));
    }
  });

  describe('health endpoint', () => {
    it('should return healthy status without auth', async () => {
      const res = await fetch(`${baseUrl}/health`);
      const data = await res.json();
      expect(res.status).toBe(200);
      expect(data.status).toBe('healthy');
      expect(data.outlook).toBe('connected');
    });
  });

  describe('authentication', () => {
    it('should reject requests without auth header', async () => {
      const res = await fetch(`${baseUrl}/api/mail/list`);
      expect(res.status).toBe(401);
      const data = await res.json();
      expect(data.code).toBe('AUTH_FAILED');
    });

    it('should accept requests with valid HMAC', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/list', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.value).toBeDefined();
    });

    it('should reject requests with wrong secret', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/list', 'wrong-secret'
      );
      expect(status).toBe(401);
      expect(data.code).toBe('AUTH_FAILED');
    });
  });

  describe('mail endpoints', () => {
    it('should list messages from Inbox', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/list', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.value).toHaveLength(1);
      expect(data.value[0].id).toBe('ENTRY001');
      expect(data.value[0].from.emailAddress.address).toBe('test@contoso.com');
    });

    it('should get single message by ID', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/ENTRY001', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.id).toBe('ENTRY001');
      expect(data.body).toBeDefined();
      expect(data.body.content).toBeTruthy();
    });

    it('should list mail folders', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/folders', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(Array.isArray(data)).toBe(true);
      expect(data[0].displayName).toBe('Inbox');
    });

    it('should search messages', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/mail/search', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.value).toHaveLength(1);
    });

    it('should create draft', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'POST', '/api/mail/draft', MOCK_SECRET,
        { to: 'recipient@contoso.com', subject: 'Test Draft', body: 'Draft body' }
      );
      expect(status).toBe(200);
      expect(data.id).toBe('DRAFT001');
      expect(data.subject).toBe('Test Draft');
    });

    it('should send draft', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'POST', '/api/mail/DRAFT001/send', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.success).toBe(true);
    });

    it('should delete message', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'DELETE', '/api/mail/ENTRY001', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.success).toBe(true);
    });
  });

  describe('calendar endpoints', () => {
    it('should list calendar events', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/calendar/events', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(data.value).toHaveLength(1);
      expect(data.value[0].subject).toBe('Mock Meeting');
      expect(data.value[0].start.dateTime).toBeDefined();
    });
  });

  describe('contacts endpoints', () => {
    it('should search contacts', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/contacts/search', MOCK_SECRET
      );
      expect(status).toBe(200);
      expect(Array.isArray(data)).toBe(true);
      expect(data[0].displayName).toBe('Mock Contact');
    });
  });

  describe('unknown routes', () => {
    it('should return 404 for unknown paths', async () => {
      const { status, data } = await bridgeRequest(
        baseUrl, 'GET', '/api/unknown', MOCK_SECRET
      );
      expect(status).toBe(404);
      expect(data.code).toBe('NOT_FOUND');
    });
  });
});

describe('Mock Bridge Server — Read-Only Mode', () => {
  let server;
  let baseUrl;

  beforeAll(async () => {
    server = createMockBridge({ readOnly: true });
    await new Promise(resolve => {
      server.listen(0, '127.0.0.1', () => {
        const { port } = server.address();
        baseUrl = `http://127.0.0.1:${port}`;
        resolve();
      });
    });
  });

  afterAll(async () => {
    if (server) {
      await new Promise(resolve => server.close(resolve));
    }
  });

  it('should allow GET requests in read-only mode', async () => {
    const { status } = await bridgeRequest(
      baseUrl, 'GET', '/api/mail/list', MOCK_SECRET
    );
    expect(status).toBe(200);
  });

  it('should block POST requests in read-only mode', async () => {
    const { status, data } = await bridgeRequest(
      baseUrl, 'POST', '/api/mail/draft', MOCK_SECRET,
      { to: 'test@test.com', subject: 'blocked' }
    );
    expect(status).toBe(403);
    expect(data.code).toBe('READ_ONLY');
  });

  it('should block DELETE requests in read-only mode', async () => {
    const { status, data } = await bridgeRequest(
      baseUrl, 'DELETE', '/api/mail/ENTRY001', MOCK_SECRET
    );
    expect(status).toBe(403);
    expect(data.code).toBe('READ_ONLY');
  });

  it('should report read-only in health endpoint', async () => {
    const res = await fetch(`${baseUrl}/health`);
    const data = await res.json();
    expect(data.mode).toBe('read-only');
  });
});
