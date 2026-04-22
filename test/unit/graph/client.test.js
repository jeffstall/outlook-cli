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
  // WHY: All Graph API endpoints start with /me for the authenticated user's
  // own mailbox. If this returns the wrong path, every mail/calendar/contacts
  // call will hit the wrong endpoint — a total functional failure.
  it('should return /me for own account', async () => {
    const client = await createTestClient();
    expect(client.userPath).toBe('/me');
  });

  // WHY: Delegate access (--as flag) re-roots all API calls to
  // /users/{email} instead of /me. The email must be URL-encoded
  // (@ → %40) or Graph will reject it. If this fails, shared-mailbox
  // and delegate scenarios are completely broken. Debug: check the
  // encodeURIComponent call in createGraphClient.
  it('should return /users/{email} for delegate access', async () => {
    const client = await createTestClient('delegate@example.com');
    expect(client.userPath).toBe('/users/delegate%40example.com');
  });
});

// ── Token acquisition ───────────────────────────────────────────────────

describe('token acquisition', () => {
  // WHY: Proves that the first API call triggers MSAL token acquisition and
  // attaches it as a Bearer header. Without this, every Graph request would
  // fail with 401. A failure here means getToken() isn't calling
  // acquireTokenSilently or isn't setting the Authorization header.
  it('should acquire token on first request', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    await client.get('/me/messages');

    expect(acquireTokenSilently).toHaveBeenCalled();
    const authHeader = mockFetch.mock.calls[0][1].headers.Authorization;
    expect(authHeader).toBe('Bearer test-token-123');
  });

  // WHY: Token acquisition involves a network round-trip to Azure AD. Without
  // caching, every API call would double in latency and risk hitting auth
  // rate limits. A failure means _cachedToken / _tokenExpiry logic is broken
  // — check the expiry comparison in getToken().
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

  // WHY: When MSAL returns no token (expired session, revoked consent),
  // the client must throw immediately with an actionable message instead of
  // silently sending an unauthenticated request. A failure here means
  // getToken() is swallowing the null result — check the null guard.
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

  // WHY: Defense-in-depth — validateTokenScopes() checks that the token
  // doesn't contain forbidden scopes like Mail.ReadWrite.All. This must
  // run on every acquisition, not just the first. A failure means the
  // security gate was bypassed — check getToken() for the call site.
  it('should validate token scopes on acquisition', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(validateTokenScopes).toHaveBeenCalled();
  });
});

// ── 401 retry ───────────────────────────────────────────────────────────

describe('401 retry', () => {
  // WHY: Azure AD tokens expire after ~1 hour. When they do, Graph returns
  // 401. The client must clear the stale cached token, re-acquire from
  // MSAL, and transparently retry — users should never see transient
  // auth failures. If this fails, check the 401 branch in handleResponse()
  // and the cache-clearing logic in getToken().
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

  // WHY: Without a retry cap, a permanently revoked token would cause an
  // infinite retry loop. The client must give up after max retries and
  // surface a clear error. A failure means the retry counter or max-retry
  // constant is wrong — check the retry loop bounds.
  it('should throw after max retries on persistent 401', async () => {
    const client = await createTestClient();

    mockFetch
      .mockResolvedValue(makeJsonResponse({ error: { message: 'Unauthorized' } }, 401));

    await expect(client.get('/me/messages')).rejects.toThrow();
  });
});

// ── 429 rate limiting ───────────────────────────────────────────────────

describe('429 rate limiting', () => {
  // WHY: Graph API returns 429 with a Retry-After header when throttled.
  // Ignoring it causes cascading failures and potential account blocking.
  // The client must pause for the specified duration then retry. A failure
  // means the 429 branch doesn't read Retry-After or doesn't delay —
  // check the setTimeout/sleep call in the retry handler.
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
  // WHY: Verifies the most common HTTP method is wired correctly. If GET
  // is broken, no read operations (list mail, view events) will work.
  it('GET should use GET method', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(mockFetch.mock.calls[0][1].method).toBe('GET');
  });

  // WHY: POST creates new resources (send mail, create events). The body
  // must be JSON-serialized. A failure means post() isn't setting the
  // method or isn't calling JSON.stringify on the payload.
  it('POST should use POST method with body', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ id: 'new' }));

    await client.post('/me/messages', { subject: 'Test' });
    expect(mockFetch.mock.calls[0][1].method).toBe('POST');
    expect(JSON.parse(mockFetch.mock.calls[0][1].body)).toEqual({ subject: 'Test' });
  });

  // WHY: PATCH updates existing resources (mark-read, flag, move). Using
  // the wrong method would create duplicates (POST) or delete (DELETE).
  it('PATCH should use PATCH method with body', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.patch('/me/messages/id', { isRead: true });
    expect(mockFetch.mock.calls[0][1].method).toBe('PATCH');
  });

  // WHY: DELETE returns 204 No Content — the client must return null
  // instead of trying to parse a JSON body (which would throw). Also
  // verifies the correct HTTP method. A failure means delete() isn't
  // routing through the 204 handler.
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
  // WHY: Several Graph operations (send, delete, move) return 204 with
  // no body. Calling .json() on a 204 throws. The client must detect
  // the status and return null. A failure means the status-check in
  // handleResponse() isn't guarding the json() call.
  it('should return null for 204 responses', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(make204Response());

    const result = await client.post('/me/messages/id/send', null);
    expect(result).toBeNull();
  });
});

// ── Error handling ──────────────────────────────────────────────────────

describe('error handling', () => {
  // WHY: Graph returns structured error objects with code + message on 4xx.
  // The client must extract the human-readable message and expose code,
  // statusCode, and technicalDetail for CLI error formatting. A failure
  // means the error-body parsing in handleResponse() is broken — check
  // the error.error.message extraction path.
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

  // WHY: Some server errors (5xx, proxy errors) return no JSON body at all.
  // The client must still produce a meaningful error using the HTTP status
  // text as fallback. A failure means the null-body fallback path is
  // missing — check handleResponse()'s guard for empty JSON.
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
  // WHY: DNS failure (ENOTFOUND) means the machine can't reach
  // graph.microsoft.com at all. The client must wrap this as a
  // NetworkError with a DNS-specific suggestion, not a raw TypeError.
  // A failure means the fetch error classifier missed the ENOTFOUND
  // pattern — check the regex in wrapFetchError().
  it('should throw NetworkError on DNS resolution failure', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed: getaddrinfo ENOTFOUND graph.microsoft.com'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
    expect(err.message).toContain('Microsoft Graph API');
    expect(err.suggestedAction).toContain('DNS');
  });

  // WHY: ECONNREFUSED typically means a proxy or firewall is blocking
  // outbound HTTPS. The suggestion must mention "refused" so users know
  // to check proxy settings, not their credentials. A failure means
  // the ECONNREFUSED pattern isn't matched in the error classifier.
  it('should throw NetworkError on connection refused', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed: connect ECONNREFUSED 127.0.0.1:443'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
    expect(err.suggestedAction).toContain('refused');
  });

  // WHY: AbortError from the fetch signal means the request exceeded the
  // timeout. The client must produce a GRAPH_TIMEOUT code with a "timed
  // out" message so callers can distinguish timeouts from other network
  // errors. A failure means the AbortError branch is missing — check
  // the error.name === 'AbortError' guard.
  it('should throw NetworkError on timeout (AbortError)', async () => {
    const client = await createTestClient();
    const abortErr = new DOMException('The operation was aborted', 'AbortError');
    mockFetch.mockRejectedValueOnce(abortErr);

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_TIMEOUT');
    expect(err.message).toContain('timed out');
  });

  // WHY: Catch-all for unexpected fetch failures (TLS errors, socket
  // resets, etc.) that don't match specific patterns. Must still produce
  // a NetworkError, not leak a raw TypeError. A failure means the
  // fallback branch in the error classifier is missing.
  it('should throw NetworkError on generic network failure', async () => {
    const client = await createTestClient();
    mockFetch.mockRejectedValueOnce(new TypeError('fetch failed'));

    const err = await client.get('/me/messages').catch(e => e);
    expect(err.name).toBe('NetworkError');
    expect(err.code).toBe('GRAPH_NETWORK_ERROR');
  });

  // WHY: If login.microsoftonline.com is unreachable during token refresh,
  // the error must be classified as AUTH_NETWORK_ERROR (not AUTH_NO_TOKEN)
  // so the user knows it's a connectivity issue, not a credential problem.
  // A failure means getToken() isn't catching MSAL network exceptions
  // separately from "no account" results.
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

  // WHY: When MSAL has no cached account (never logged in, or cache was
  // cleared), the error must say "run auth login" — not a network
  // suggestion. This is the primary "not authenticated" path. A failure
  // means the reason-to-error mapping for 'no_account' is broken.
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

  // WHY: Refresh tokens expire after ~90 days of inactivity. The message
  // must say "expired" and direct to re-login, not suggest network
  // troubleshooting. A failure means the 'refresh_token_expired' reason
  // isn't mapped to AUTH_TOKEN_EXPIRED.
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

  // WHY: When the user's Azure AD password changes, existing refresh
  // tokens are revoked. The error must mention "new password" so the
  // user knows to re-authenticate, not assume a bug. A failure means
  // the 'password_changed' reason isn't mapped correctly.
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

  // WHY: When the Azure App Registration lacks required API permissions,
  // MSAL returns 'scopes_unauthorized'. The suggestion must point to
  // Azure portal, not the CLI config. A failure means this auth-failure
  // reason produces a generic error instead of the Azure-specific guidance.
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

  // WHY: Microsoft throttles auth requests when too many are made in a
  // short window. The error must say "Wait" so the user doesn't hammer
  // the endpoint further. A failure means the 'rate_limited' reason
  // isn't mapped to AUTH_RATE_LIMITED with a wait suggestion.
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
  // WHY: Command handlers pass relative paths like "/me/messages". The
  // client must prepend the Graph v1.0 base URL. If this breaks, every
  // API call gets a malformed URL and fetch throws. Debug: check the
  // GRAPH_BASE_URL constant and URL concatenation in request().
  it('should prepend Graph base URL for relative paths', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({}));

    await client.get('/me/messages');
    expect(mockFetch.mock.calls[0][0]).toBe('https://graph.microsoft.com/v1.0/me/messages');
  });

  // WHY: Pagination nextLinks are full URLs returned by Graph. The client
  // must pass them through verbatim — prepending the base URL again would
  // double it and break the request. A failure means the "starts with
  // http" check in request() is missing or wrong.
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
  // WHY: Commands like "mail read" pass Prefer headers to control body
  // content type (text vs HTML). Custom headers must merge with defaults
  // (Authorization, Content-Type), not replace them. A failure means the
  // header merge uses assignment instead of spread/Object.assign.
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
  // WHY: Graph returns paginated results with @odata.nextLink. getAllPages()
  // must follow the chain until no nextLink remains, concatenating all
  // value arrays. If this fails, commands like "mail list" will silently
  // return only the first page. Debug: check the while loop condition
  // and the value-array concatenation in getAllPages().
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

  // WHY: Without a maxPages safety valve, a misconfigured query could
  // fetch thousands of pages and exhaust memory or hit rate limits.
  // The limit must stop pagination even when nextLink is still present.
  // A failure means the page counter or the maxPages option is ignored.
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

  // WHY: The base case for pagination — a single-page result with no
  // nextLink. getAllPages() must return immediately without making
  // extra requests. A failure means the loop doesn't check for a
  // missing nextLink before fetching the next page.
  it('should stop when no nextLink is present', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [{ id: '1' }] }));

    const results = await client.getAllPages('/me/messages');
    expect(results).toHaveLength(1);
    expect(mockFetch).toHaveBeenCalledTimes(1);
  });

  // WHY: An empty mailbox returns { value: [] } with no nextLink.
  // getAllPages() must handle this gracefully and return [], not null
  // or undefined. A failure means the value-array concatenation or
  // the initial accumulator isn't handling the empty-array edge case.
  it('should handle empty value arrays', async () => {
    const client = await createTestClient();
    mockFetch.mockResolvedValueOnce(makeJsonResponse({ value: [] }));

    const results = await client.getAllPages('/me/messages');
    expect(results).toEqual([]);
  });
});
