/**
 * Microsoft Graph API HTTP client.
 *
 * Wraps the Graph REST API (https://graph.microsoft.com/v1.0) with:
 *   - Automatic token acquisition via MSAL (silent → cached → refresh)
 *   - Token validation (defense-in-depth scope check on every request)
 *   - 401 retry (token expired mid-request → clear cache, re-acquire, retry)
 *   - 429 rate-limit handling (respect Retry-After header)
 *   - Pagination support (follow @odata.nextLink)
 *   - Delegate access (/users/{email} instead of /me when --as is used)
 *
 * All Graph API modules (mail.js, calendar.js, contacts.js) use this client.
 * They call client.get/post/patch/delete with Graph API paths, and the client
 * handles authentication, retries, and error formatting.
 */
import { acquireTokenSilently, createMsalClient } from '../auth/msal-client.js';
import { validateTokenScopes } from '../security/token-validator.js';
import { AuthError, GraphApiError, NetworkError } from '../errors.js';
import { getTelemetry } from '../telemetry/collector.js';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

/**
 * Create an authenticated Graph API client for a specific account.
 *
 * @param {string} accountAlias - Account nickname (matches the encrypted cache file)
 * @param {object} accountConfig - Account config from accounts.json (clientId, tenantId)
 * @param {object} [options] - Additional options
 * @param {string} [options.delegateFor] - Email address for delegate access.
 *   When set, all API calls target /users/{email}/ instead of /me/.
 *   Requires the mailbox owner to have granted delegate permissions.
 */
export async function createGraphClient(accountAlias, accountConfig, options = {}) {
  // Bridge accounts route through a COM Bridge server, not Graph API.
  // Node.js doesn't implement the bridge provider — only the C# runtime does.
  if (accountConfig.provider === 'bridge') {
    throw new Error(
      `Account "${accountAlias}" uses provider: "bridge", which is only supported by the C# runtime (publish/win-x64/outlook-cli.exe). ` +
      'The Node.js runtime only supports the "graph" provider.'
    );
  }

  const msalClient = await createMsalClient(
    accountAlias,
    accountConfig.clientId,
    accountConfig.tenantId
  );

  // Pass account mode and custom scopes so token acquisition uses the right scopes
  const scopeOptions = {
    customScopes: accountConfig.scopes,
    mode: accountConfig.mode,
  };

  return new GraphClient(msalClient, accountAlias, options.delegateFor, scopeOptions);
}

/**
 * Core HTTP client for Microsoft Graph API.
 *
 * One GraphClient instance is created per CLI command invocation. It holds a
 * reference to the MSAL client for token acquisition and an in-memory token
 * cache to avoid redundant disk I/O (MSAL's encrypted cache lives on disk).
 *
 * WHY in-memory caching on top of MSAL's cache: MSAL's acquireTokenSilent()
 * triggers beforeCacheAccess (decrypt from disk) on every call. For commands
 * that make multiple Graph API calls (e.g., list + fetch details), the disk
 * decryption overhead is noticeable. The in-memory cache short-circuits this
 * for the common case where the token is still valid.
 */
class GraphClient {
  constructor(msalClient, accountAlias, delegateFor, scopeOptions = {}) {
    this.msalClient = msalClient;
    this.accountAlias = accountAlias;
    this.delegateFor = delegateFor || null;
    this.scopeOptions = scopeOptions;
    this._cachedToken = null;  // In-memory token cache (avoids disk reads on every call)
    this._tokenExpiry = 0;     // Epoch ms when cached token expires
  }

  /**
   * Get the base user path for Graph API requests.
   *
   * This is the key mechanism for delegate access:
   *   - Own account: /me (default)
   *   - Delegate:    /users/fred%40example.com
   *
   * All graph API modules (mail.js, calendar.js, contacts.js) prepend this
   * to their endpoint paths. Microsoft Graph handles permission enforcement
   * server-side — if you don't have delegate access, you get 403.
   */
  get userPath() {
    if (this.delegateFor) {
      return `/users/${encodeURIComponent(this.delegateFor)}`;
    }
    return '/me';
  }

  /**
   * Get a valid access token, refreshing if needed.
   *
   * Token lifecycle:
   *   1. Check in-memory cache (fast path — no disk I/O)
   *   2. If expired, call MSAL acquireTokenSilently (may refresh via network)
   *   3. Validate token scopes (defense-in-depth — reject if Mail.Send present)
   *   4. Cache the new token in memory with 1-minute buffer before expiry
   *
   * @throws {Error} If no valid token exists (user must re-authenticate)
   */
  async getToken() {
    const now = Date.now();
    // Use cached token if it's still valid (with 60s safety buffer)
    if (this._cachedToken && now < this._tokenExpiry - 60_000) {
      return this._cachedToken;
    }

    let tokenResponse;
    try {
      tokenResponse = await acquireTokenSilently(this.msalClient, this.scopeOptions);
    } catch (err) {
      // Network errors during token refresh — don't mislead user about auth state
      if (err instanceof NetworkError) {
        throw err;
      }
      if (isNetworkError(err)) {
        throw NetworkError.authNetworkError(this.accountAlias, err);
      }
      throw err;
    }

    const { result, reason } = tokenResponse;

    if (!result) {
      // Provide specific error messages based on WHY the token is unavailable
      switch (reason) {
        case 'no_account':
          throw AuthError.noToken(this.accountAlias);
        case 'refresh_token_expired':
          throw AuthError.tokenExpired(this.accountAlias);
        case 'password_changed':
          throw new AuthError(
            `Password changed for account "${this.accountAlias}".`,
            {
              code: 'AUTH_PASSWORD_CHANGED',
              suggestedAction: `Run \`outlook-cli auth login --account ${this.accountAlias}\` to re-authenticate with your new password.`,
            }
          );
        case 'mfa_required':
          throw new AuthError(
            `Multi-factor authentication required for account "${this.accountAlias}".`,
            {
              code: 'AUTH_MFA_REQUIRED',
              suggestedAction: `Run \`outlook-cli auth login --account ${this.accountAlias}\` to complete MFA.`,
            }
          );
        case 'consent_required':
          throw new AuthError(
            `New permissions required for account "${this.accountAlias}".`,
            {
              code: 'AUTH_CONSENT_REQUIRED',
              suggestedAction: `Run \`outlook-cli auth login --account ${this.accountAlias}\` to grant new permissions. This happens after a CLI update that adds new features (e.g., OneDrive support).`,
              technicalDetail: 'The cached token was granted with fewer scopes than the current version requires. A fresh login will request all needed permissions.',
            }
          );
        case 'interaction_required':
          throw new AuthError(
            `Re-authentication required for account "${this.accountAlias}".`,
            {
              code: 'AUTH_INTERACTION_REQUIRED',
              suggestedAction: `Run \`outlook-cli auth login --account ${this.accountAlias}\` to re-authenticate. This can happen after a CLI update that adds new permissions.`,
              technicalDetail: 'The identity provider requires interactive authentication. This commonly occurs when new API scopes are added in a CLI update.',
            }
          );
        case 'scopes_unauthorized':
          throw new AuthError(
            `Some requested API scopes are not authorized in the Azure App Registration for account "${this.accountAlias}".`,
            {
              code: 'AUTH_SCOPES_UNAUTHORIZED',
              suggestedAction: `Run \`outlook-cli auth login --account ${this.accountAlias}\` to re-authenticate. If the error persists, check that all required scopes are added to your Azure App Registration's API permissions (portal.azure.com → App registrations → API permissions).`,
              technicalDetail: 'The identity provider rejected the token request because one or more requested scopes are not configured in the Azure App Registration. This commonly happens after a CLI update that adds optional features (e.g., OneDrive).',
            }
          );
        case 'rate_limited':
          throw new AuthError(
            `Too many authentication attempts for account "${this.accountAlias}". Microsoft has temporarily blocked token requests.`,
            {
              code: 'AUTH_RATE_LIMITED',
              suggestedAction: `Wait 5–10 minutes, then try again. If the problem persists, run \`outlook-cli auth login --account ${this.accountAlias}\` to get a fresh token.`,
              technicalDetail: 'Microsoft Entra ID detected too many token requests in a short period and activated abuse protection (AADSTS70000). This is temporary and resolves after a cooldown period.',
            }
          );
        default:
          throw AuthError.noToken(this.accountAlias);
      }
    }

    // Defense-in-depth: validate scopes on every token acquisition.
    // This catches the case where someone adds Mail.Send to the App Registration
    // after initial setup.
    validateTokenScopes(result);

    this._cachedToken = result.accessToken;
    this._tokenExpiry = result.expiresOn?.getTime() || (now + 3600_000);
    return this._cachedToken;
  }

  /**
   * Make a GET request to the Graph API.
   */
  async get(path, options = {}) {
    return this.request('GET', path, null, options);
  }

  /**
   * Make a POST request to the Graph API.
   */
  async post(path, body, options = {}) {
    return this.request('POST', path, body, options);
  }

  /**
   * Make a PATCH request to the Graph API.
   */
  async patch(path, body, options = {}) {
    return this.request('PATCH', path, body, options);
  }

  /**
   * Make a PUT request to the Graph API (used for file uploads).
   */
  async put(path, body, options = {}) {
    return this.request('PUT', path, body, options);
  }

  /**
   * Make a DELETE request to the Graph API.
   */
  async delete(path, options = {}) {
    return this.request('DELETE', path, null, options);
  }

  /**
   * Core HTTP request method with retry logic.
   *
   * Retry behavior:
   *   - 401 Unauthorized → Clear token cache, re-acquire, retry (token may have expired)
   *   - 429 Too Many Requests → Wait for Retry-After seconds, then retry
   *   - Other errors → Throw immediately (no retry)
   *
   * @param {string} method - HTTP method (GET, POST, PATCH, DELETE)
   * @param {string} path - Graph API path (e.g., /me/messages) or full URL
   * @param {object|null} body - Request body (JSON-serializable) or null
   * @param {object} options - Request options (headers, maxRetries)
   */
  async request(method, path, body, options = {}) {
    const maxRetries = options.maxRetries ?? 2;
    // Support both relative paths (/me/messages) and full URLs (@odata.nextLink)
    const url = path.startsWith('http') ? path : `${GRAPH_BASE}${path}`;
    const timeoutMs = options.timeout ?? 30_000;
    const telemetry = getTelemetry();
    const requestStart = Date.now();

    for (let attempt = 0; attempt <= maxRetries; attempt++) {
      const token = await this.getToken();

      const headers = {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
        ...options.headers, // Allow callers to override (e.g., Prefer header for timezone)
      };

      const fetchOptions = { method, headers };
      if (body) {
        // Buffer/ArrayBuffer bodies are sent raw (file uploads).
        // Objects are JSON-serialized.
        fetchOptions.body = Buffer.isBuffer(body) || body instanceof ArrayBuffer
          ? body
          : JSON.stringify(body);
      }

      // Abort controller provides request timeout protection
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), timeoutMs);
      fetchOptions.signal = controller.signal;

      let response;
      try {
        response = await fetch(url, fetchOptions);
      } catch (fetchError) {
        clearTimeout(timer);
        const durationMs = Date.now() - requestStart;
        if (fetchError.name === 'AbortError') {
          telemetry.emit({
            event: 'graph.error',
            account: this.accountAlias,
            graphEndpoint: path,
            graphMethod: method,
            graphStatusCode: 0,
            durationMs,
            metadata: { error: 'timeout' },
          });
          throw NetworkError.timeout(`Graph API ${method} ${path}`);
        }
        telemetry.emit({
          event: 'graph.error',
          account: this.accountAlias,
          graphEndpoint: path,
          graphMethod: method,
          graphStatusCode: 0,
          durationMs,
          metadata: { error: fetchError.message },
        });
        throw NetworkError.connectionFailed('Microsoft Graph API', fetchError);
      }
      clearTimeout(timer);

      // 401 = token expired between getToken() and the request arriving.
      // Clear the in-memory cache so getToken() refreshes on the next attempt.
      if (response.status === 401 && attempt < maxRetries) {
        this._cachedToken = null;
        this._tokenExpiry = 0;
        continue;
      }

      // 429 = Microsoft Graph rate limiting.
      // The Retry-After header tells us how long to wait (in seconds).
      if (response.status === 429 && attempt < maxRetries) {
        const retryAfter = parseInt(response.headers.get('Retry-After') || '5', 10);
        telemetry.emit({
          event: 'graph.throttle',
          account: this.accountAlias,
          graphEndpoint: path,
          graphMethod: method,
          graphStatusCode: 429,
          waitMs: retryAfter * 1000,
          durationMs: Date.now() - requestStart,
        });
        console.error(`Rate limited. Waiting ${retryAfter}s...`);
        await sleep(retryAfter * 1000);
        continue;
      }

      // 204 No Content = success with no body (e.g., send, delete operations)
      if (response.status === 204) {
        telemetry.emit({
          event: 'graph.request',
          account: this.accountAlias,
          graphEndpoint: path,
          graphMethod: method,
          graphStatusCode: 204,
          durationMs: Date.now() - requestStart,
        });
        return null;
      }

      // Binary response requested (file downloads).
      // Returns a Buffer instead of parsing JSON.
      if (options.raw) {
        if (!response.ok) {
          telemetry.emit({
            event: 'graph.error',
            account: this.accountAlias,
            graphEndpoint: path,
            graphMethod: method,
            graphStatusCode: response.status,
            durationMs: Date.now() - requestStart,
          });
          throw GraphApiError.fromResponse(response.status, null, path);
        }
        telemetry.emit({
          event: 'graph.request',
          account: this.accountAlias,
          graphEndpoint: path,
          graphMethod: method,
          graphStatusCode: response.status,
          durationMs: Date.now() - requestStart,
        });
        const arrayBuffer = await response.arrayBuffer();
        return Buffer.from(arrayBuffer);
      }

      const responseBody = await response.json().catch(() => null);

      if (!response.ok) {
        telemetry.emit({
          event: 'graph.error',
          account: this.accountAlias,
          graphEndpoint: path,
          graphMethod: method,
          graphStatusCode: response.status,
          durationMs: Date.now() - requestStart,
        });
        throw GraphApiError.fromResponse(response.status, responseBody, path);
      }

      telemetry.emit({
        event: 'graph.request',
        account: this.accountAlias,
        graphEndpoint: path,
        graphMethod: method,
        graphStatusCode: response.status,
        durationMs: Date.now() - requestStart,
        graphItemCount: responseBody?.value?.length ?? null,
      });

      return responseBody;
    }

    telemetry.emit({
      event: 'graph.error',
      account: this.accountAlias,
      graphEndpoint: path,
      graphMethod: method,
      graphStatusCode: 0,
      durationMs: Date.now() - requestStart,
      metadata: { error: 'max_retries_exceeded' },
    });
    throw new GraphApiError('Max retries exceeded for Graph API request.', {
      code: 'GRAPH_MAX_RETRIES',
      suggestedAction: 'Try again later.',
      technicalDetail: `${method} ${path} failed after ${maxRetries + 1} attempts.`,
    });
  }

  /**
   * Fetch all pages of a paginated Graph API response.
   *
   * Microsoft Graph returns paginated results with @odata.nextLink.
   * This method follows those links to collect all results.
   *
   * @param {string} path - Initial Graph API path
   * @param {object} options - Request options + maxPages limit (default: 10)
   * @returns {Array} All values from all pages
   */
  async getAllPages(path, options = {}) {
    const allValues = [];
    let nextUrl = path;
    const maxPages = options.maxPages ?? 10;

    for (let page = 0; page < maxPages; page++) {
      const response = await this.get(nextUrl, options);

      if (response.value) {
        allValues.push(...response.value);
      }

      // @odata.nextLink is a full URL for the next page of results
      if (response['@odata.nextLink']) {
        nextUrl = response['@odata.nextLink'];
      } else {
        break; // No more pages
      }
    }

    return allValues;
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Detect network-level errors from MSAL or fetch.
 *
 * WHY this matters: When token refresh fails, we need to tell the user
 * "your network is down" (transient, retry later) vs "your token expired"
 * (permanent, re-login required). MSAL throws generic errors for both cases,
 * so we inspect error codes and messages to classify.
 *
 * The error codes checked are Node.js system error codes (ENOTFOUND, etc.)
 * which come from libuv. The message checks catch cases where the code is
 * wrapped in a higher-level error object.
 */
function isNetworkError(err) {
  const msg = err?.message || '';
  const code = err?.code || '';
  return (
    code === 'ENOTFOUND' || code === 'ECONNREFUSED' || code === 'ETIMEDOUT' ||
    code === 'ENETUNREACH' || code === 'ECONNRESET' || code === 'ERR_NETWORK' ||
    msg.includes('ENOTFOUND') || msg.includes('ECONNREFUSED') ||
    msg.includes('ETIMEDOUT') || msg.includes('ENETUNREACH') ||
    msg.includes('fetch failed') || msg.includes('network')
  );
}
