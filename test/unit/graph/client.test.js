/**
 * Tests for the Graph API HTTP client (src/node/graph/client.js).
 *
 * The GraphClient class is the HTTP transport layer for all Graph API calls.
 * It handles token acquisition (via MSAL), automatic token refresh, and
 * retry logic for transient failures.
 *
 * These tests construct the client with mock dependencies to verify:
 * - Token acquisition and caching (acquireTokenSilently → Bearer header)
 * - 401 retry: clear cached token → re-acquire → retry request
 * - 429 rate limiting: respect Retry-After header → retry after delay
 * - HTTP method routing (GET, POST, PATCH, DELETE)
 * - 204 No Content handling (return null, not parse JSON)
 * - Graph error message extraction from 4xx/5xx responses
 * - URL construction (relative → full Graph URL, pass-through for full URLs)
 * - Custom header merging (Prefer header for body content type)
 * - Pagination via getAllPages() following @odata.nextLink chains
 * - Delegate access path (/me vs /users/{email})
 * - Token scope validation on every acquisition (defense-in-depth)
 *
 * Related: src/node/auth/msal-client.js (MSAL token acquisition)
 *          src/node/security/token-validator.js (scope validation)
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';

// Mock the auth and security modules before importing the client
vi.mock('../../../src/node/auth/msal-client.js', () => ({
  createMsalClient: vi.fn(),
  acquireTokenSilently: vi.fn(),
}));

vi.mock('../../../src/node/security/token-validator.js', () => ({
  validateTokenScopes: vi.fn(),
}));

// Stub global fetch
const mockFetch = vi.fn();
vi.stubGlobal('fetch', mockFetch);

import { createGraphClient } from '../../../src/node/graph/client.js';
import { createMsalClient, acquireTokenSilently } from '../../../src/node/auth/msal-client.js';
import { validateTokenScopes } from '../../../src/node/security/token-validator.js';

// ── Helpers ─────────────────────────────────────────────────────────────

function makeJsonResponse(body, status = 200, headers = {}) {
  return {
    ok: status >= 200 && status < 300,
    status,
    statusText: status === 200 ? 'OK' : 'Error',
    headers: {
      get: (name) => headers[name] || null,
    },
    json: () => Promise.resolve(body),
  };
}

function make204Response() {
  return {
    ok: true,
    status: 204,
    statusText: 'No Content',
    headers: { get: () => null },
    json: () => Promise.reject(new Error('No body')),
  };
}

async function createTestClient(delegateFor) {
  createMsalClient.mockResolvedValue({});
  acquireTokenSilently.mockResolvedValue({
    result: {
      accessToken: 'test-token-123',
      expiresOn: new Date(Date.now() + 3600_000),
    },
    reason: null,
  });
  validateTokenScopes.mockImplementation(() => {});

  return createGraphClient('test-account', {
    clientId: 'client-id',
    tenantId: 'tenant-id',
  }, { delegateFor });
}

beforeEach(() => {
  vi.clearAllMocks();
  mockFetch.mockReset();
});

// ── userPath ────────────────────────────────────────────────────────────

describe('userPath', () => {
  it('should return /me for own account', async () => {
    const client = await createTestClient();
    expect(client.userPath).toBe('/me');
  });

  it('should return /users/{email} for delegate access', async () => {
    const client = await createTestClient('delegate@example.com');
    expect(client.userPath).toBe('/users/delegate%40example.com');
  });
});

// ── Token acquisition ───────────────────────────────────────────────────

describe('token acquisition', () => {
  it('should acquire token on first request', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    await client.get('/me/messages');

    expect(acquireTokenSilently).toHaveBeenCalled();
    const authHeader = mockFetch.mock.calls[0][1].headers.Authorization;
    expect(authHeader).toBe('Bearer test-token-123');
  });

  it('should cache token for subsequent requests', async () => {
    const client = await createTestClient();
    mockFetch
      .mockResolvedValueOnce(makeJsonResponse({ value: [] }))
      .mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    await client.get('/me/messages');
    await client.get('/me/messages');

    // acquireTokenSilently called once during createTestClient setup + once on first get
    // Second get should use cached token
    const callCount = acquireTokenSilently.mock.calls.length;
    // Token acquired once and cached
    expect(callCount).toBeLessThanOrEqual(2);
  });

  it('should throw when no valid token', async () => {
    createMsalClient.mockResolvedValue({});
    acquireTokenSilently.mockResolvedValue({ result: null, reason: 'no_account' });
    validateTokenScopes.mockImplementation(() => {});

    const client = await createGraphClient('test', {
      clientId: 'c',
      tenantId: 't',
    });

    // Clear cached token so getToken() tries MSAL
    client._cachedToken = null;
    client._tokenExpiry = 0;

    await expect(client.get('/me/messages')).rejects.toThrow(/No valid token/);
  });

  it('should validate token scopes on acquisition', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(validateTokenScopes).toHaveBeenCalled();
  });
});

// ── 401 retry ───────────────────────────────────────────────────────────

describe('401 retry', () => {
  it('should clear cache and retry on 401', async () => {
    const client = await createTestClient();

    // First call: 401 → retry
    mockFetch
      .mockResolvedValueOnce(makeJsonResponse({ error: { message: 'Unauthorized' } }, 401))
      .mockResolvedValueOnce(makeJsonResponse({ value: ['success'] }));

    // Return fresh token on retry
    acquireTokenSilently.mockResolvedValue({
      result: {
        accessToken: 'fresh-token',
        expiresOn: new Date(Date.now() + 3600_000),
      },
      reason: null,
    });

    const result = await client.get('/me/messages');
    expect(result.value).toEqual(['success']);
    expect(mockFetch).toHaveBeenCalledTimes(2);
  });

  it('should throw after max retries on persistent 401', async () => {
    const client = await createTestClient();

    mockFetch
      .mockResolvedValue(makeJsonResponse({ error: { message: 'Unauthorized' } }, 401));

    await expect(client.get('/me/messages')).rejects.toThrow();
  });
});

// ── 429 rate limiting ───────────────────────────────────────────────────

describe('429 rate limiting', () => {
  it('should retry after Retry-After delay on 429', async () => {
    const client = await createTestClient();

    mockFetch
      .mockResolvedValueOnce(makeJsonResponse(
        { error: { message: 'Too many requests' } },
        429,
        { 'Retry-After': '1' }
      ))
      .mockResolvedValueOnce(makeJsonResponse({ value: ['data'] }));

    // Suppress console.error from rate limit message
    const consoleSpy = vi.spyOn(console, 'error').mockImplementation(() => {});

    const result = await client.get('/me/messages');
    expect(result.value).toEqual(['data']);
    expect(mockFetch).toHaveBeenCalledTimes(2);

    consoleSpy.mockRestore();
  });
});

// ── HTTP methods ────────────────────────────────────────────────────────

describe('HTTP methods', () => {
  it('GET should use GET method', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(mockFetch.mock.calls[0][1].method).toBe('GET');
  });

  it('POST should use POST method with body', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ id: 'new' }));

    await client.post('/me/messages', { subject: 'Test' });
    expect(mockFetch.mock.calls[0][1].method).toBe('POST');
    expect(JSON.parse(mockFetch.mock.calls[0][1].body)).toEqual({ subject: 'Test' });
  });

  it('PATCH should use PATCH method with body', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.patch('/me/messages/id', { isRead: true });
    expect(mockFetch.mock.calls[0][1].method).toBe('PATCH');
  });

  it('DELETE should use DELETE method', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(make204Response());

    const result = await client.delete('/me/messages/id');
    expect(mockFetch.mock.calls[0][1].method).toBe('DELETE');
    expect(result).toBeNull();
  });
});

// ── 204 No Content ──────────────────────────────────────────────────────

describe('204 No Content', () => {
  it('should return null for 204 responses', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(make204Response());

    const result = await client.post('/me/messages/id/send', null);
    expect(result).toBeNull();
  });
});

// ── Error handling ──────────────────────────────────────────────────────

describe('error handling', () => {
  it('should throw with Graph error message on 4xx', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse(
      { error: { code: 'ErrorItemNotFound', message: 'The specified object was not found.' } },
      404
    ));

    const err = await client.get('/me/messages/bad-id').catch(e => e);
    expect(err.message).toContain('not found');
    expect(err.statusCode).toBe(404);
    expect(err.code).toBe('GRAPH_NOT_FOUND');
    expect(err.technicalDetail).toContain('ErrorItemNotFound');
  });

  it('should throw with status text when no error body', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce({
      ok: false,
      status: 500,
      statusText: 'Internal Server Error',
      headers: { get: () => null },
      json: () => Promise.resolve(null),
    });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.message).toContain('500');
    expect(err.statusCode).toBe(500);
  });
});

// ── Network error handling ──────────────────────────────────────────────

describe('network error handling', () => {
  it('should throw NetworkError on DNS resolution failure', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed: getaddrinfo ENOTFOUND graph.microsoft.com'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
    expect(err.message).toContain('Microsoft Graph API');
    expect(err.suggestedAction).toContain('DNS');
  });

  it('should throw NetworkError on connection refused', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed: connect ECONNREFUSED 127.0.0.1:443'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
    expect(err.suggestedAction).toContain('refused');
  });

  it('should throw NetworkError on timeout (AbortError)', async () => {
    const client = await createTestClient();
    const abortErr = new DOMException('The operation was aborted', 'AbortError');
    mockFetch.mockRejectedValueOnce(abortErr);

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_TIMEOUT');
    expect(err.message).toContain('timed out');
  });

  it('should throw NetworkError on generic network failure', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
  });

  it('should throw NetworkError when token refresh fails due to network', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    // First call succeeds (from createTestClient), expire it
    client._cachedToken = null;
    client._tokenExpiry = 0;

    const netErr = new Error('fetch failed: getaddrinfo ENOTFOUND login.microsoftonline.com');
    netErr.code = 'ENOTFOUND';
    mockAcquire.mockRejectedValueOnce(netErr);

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('AUTH_NETWORK_ERROR');
    expect(err.suggestedAction).toContain('network issue, not an auth issue');
  });

  it('should throw AuthError when no token exists (not a network error)', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    client._cachedToken = null;
    client._tokenExpiry = 0;

    mockAcquire.mockResolvedValueOnce({ result: null, reason: 'no_account' });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('AuthError');
    expect(err.code).toBe('AUTH_NO_TOKEN');
    expect(err.suggestedAction).toContain('auth login');
  });

  it('should throw specific AuthError when refresh token expired', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    client._cachedToken = null;
    client._tokenExpiry = 0;

    mockAcquire.mockResolvedValueOnce({ result: null, reason: 'refresh_token_expired' });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('AuthError');
    expect(err.code).toBe('AUTH_TOKEN_EXPIRED');
    expect(err.message).toContain('expired');
  });

  it('should throw specific AuthError when password changed', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    client._cachedToken = null;
    client._tokenExpiry = 0;

    mockAcquire.mockResolvedValueOnce({ result: null, reason: 'password_changed' });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('AuthError');
    expect(err.code).toBe('AUTH_PASSWORD_CHANGED');
    expect(err.suggestedAction).toContain('new password');
  });

  it('should throw specific AuthError when scopes are unauthorized', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    client._cachedToken = null;
    client._tokenExpiry = 0;

    mockAcquire.mockResolvedValueOnce({ result: null, reason: 'scopes_unauthorized' });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('AuthError');
    expect(err.code).toBe('AUTH_SCOPES_UNAUTHORIZED');
    expect(err.message).toContain('not authorized');
    expect(err.suggestedAction).toContain('Azure App Registration');
  });

  it('should throw specific AuthError when rate limited by Microsoft', async () => {
    const { acquireTokenSilently: mockAcquire } = await import('../../../src/node/auth/msal-client.js');
    const client = await createTestClient();
    client._cachedToken = null;
    client._tokenExpiry = 0;

    mockAcquire.mockResolvedValueOnce({ result: null, reason: 'rate_limited' });

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('AuthError');
    expect(err.code).toBe('AUTH_RATE_LIMITED');
    expect(err.message).toContain('Too many authentication attempts');
    expect(err.suggestedAction).toContain('Wait');
  });
});

// ── URL construction ────────────────────────────────────────────────────

describe('URL construction', () => {
  it('should prepend Graph base URL for relative paths', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(mockFetch.mock.calls[0][0]).toBe('https://graph.microsoft.com/v1.0/me/messages');
  });

  it('should use full URL when path starts with http', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    const fullUrl = 'https://graph.microsoft.com/v1.0/me/messages?$skip=25';
    await client.get(fullUrl);
    expect(mockFetch.mock.calls[0][0]).toBe(fullUrl);
  });
});

// ── Custom headers ──────────────────────────────────────────────────────

describe('custom headers', () => {
  it('should merge custom headers with defaults', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages', {
      headers: { 'Prefer': 'outlook.body-content-type="text"' },
    });

    const headers = mockFetch.mock.calls[0][1].headers;
    expect(headers['Prefer']).toBe('outlook.body-content-type="text"');
    expect(headers['Authorization']).toContain('Bearer');
    expect(headers['Content-Type']).toBe('application/json');
  });
});

// ── Pagination ──────────────────────────────────────────────────────────

describe('getAllPages', () => {
  it('should follow @odata.nextLink until exhausted', async () => {
    const client = await createTestClient();
    mockFetch
      .mockResolvedValueOnce(makeJsonResponse({
        value: [{ id: '1' }, { id: '2' }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skip=2',
      }))
      .mockResolvedValueOnce(makeJsonResponse({
        value: [{ id: '3' }],
      }));

    const results = await client.getAllPages('/me/messages');
    expect(results).toHaveLength(3);
    expect(results.map(r => r.id)).toEqual(['1', '2', '3']);
  });

  it('should respect maxPages limit', async () => {
    const client = await createTestClient();

    // Return nextLink on every page
    mockFetch.mockImplementation(() =>
      Promise.resolve(makeJsonResponse({
        value: [{ id: 'x' }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skip=999',
      }))
    );

    const results = await client.getAllPages('/me/messages', { maxPages: 3 });
    expect(results).toHaveLength(3);
    expect(mockFetch).toHaveBeenCalledTimes(3);
  });

  it('should stop when no nextLink is present', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [{ id: '1' }] }));

    const results = await client.getAllPages('/me/messages');
    expect(results).toHaveLength(1);
    expect(mockFetch).toHaveBeenCalledTimes(1);
  });

  it('should handle empty value arrays', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    const results = await client.getAllPages('/me/messages');
    expect(results).toEqual([]);
  });
});
