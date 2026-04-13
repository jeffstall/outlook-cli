import { acquireTokenSilently, createMsalClient } from '../auth/msal-client.js';
import { validateTokenScopes } from '../security/token-validator.js';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

/**
 * Create an authenticated Graph API client for an account.
 * @param {string} accountAlias - account alias
 * @param {object} accountConfig - account config (clientId, tenantId)
 * @param {object} [options] - options
 * @param {string} [options.delegateFor] - email address to access as delegate
 */
export async function createGraphClient(accountAlias, accountConfig, options = {}) {
  const msalClient = await createMsalClient(
    accountAlias,
    accountConfig.clientId,
    accountConfig.tenantId
  );

  return new GraphClient(msalClient, accountAlias, options.delegateFor);
}

class GraphClient {
  constructor(msalClient, accountAlias, delegateFor) {
    this.msalClient = msalClient;
    this.accountAlias = accountAlias;
    this.delegateFor = delegateFor || null;
    this._cachedToken = null;
    this._tokenExpiry = 0;
  }

  /**
   * Get the base user path for Graph API requests.
   * Returns '/me' for own account, '/users/{email}' for delegate access.
   */
  get userPath() {
    if (this.delegateFor) {
      return `/users/${encodeURIComponent(this.delegateFor)}`;
    }
    return '/me';
  }

  /**
   * Get a valid access token, refreshing if needed.
   */
  async getToken() {
    const now = Date.now();
    if (this._cachedToken && now < this._tokenExpiry - 60_000) {
      return this._cachedToken;
    }

    const result = await acquireTokenSilently(this.msalClient);
    if (!result) {
      throw new Error(
        `No valid token for account "${this.accountAlias}". Run \`outlook-cli auth login --account ${this.accountAlias}\` to authenticate.`
      );
    }

    // Defense-in-depth: validate scopes on every token acquisition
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
   * Make a DELETE request to the Graph API.
   */
  async delete(path, options = {}) {
    return this.request('DELETE', path, null, options);
  }

  /**
   * Core request method with retry, rate-limit handling, and error formatting.
   */
  async request(method, path, body, options = {}) {
    const maxRetries = options.maxRetries ?? 2;
    const url = path.startsWith('http') ? path : `${GRAPH_BASE}${path}`;

    for (let attempt = 0; attempt <= maxRetries; attempt++) {
      const token = await this.getToken();

      const headers = {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
        ...options.headers,
      };

      const fetchOptions = { method, headers };
      if (body) {
        fetchOptions.body = JSON.stringify(body);
      }

      const response = await fetch(url, fetchOptions);

      // Handle 401 — token expired, clear cache and retry
      if (response.status === 401 && attempt < maxRetries) {
        this._cachedToken = null;
        this._tokenExpiry = 0;
        continue;
      }

      // Handle 429 — rate limited, wait and retry
      if (response.status === 429 && attempt < maxRetries) {
        const retryAfter = parseInt(response.headers.get('Retry-After') || '5', 10);
        console.error(`Rate limited. Waiting ${retryAfter}s...`);
        await sleep(retryAfter * 1000);
        continue;
      }

      // Handle 204 No Content
      if (response.status === 204) {
        return null;
      }

      const responseBody = await response.json().catch(() => null);

      if (!response.ok) {
        const error = new Error(
          responseBody?.error?.message || `Graph API error: ${response.status} ${response.statusText}`
        );
        error.statusCode = response.status;
        error.graphError = responseBody?.error;
        throw error;
      }

      return responseBody;
    }

    throw new Error('Max retries exceeded');
  }

  /**
   * Fetch all pages of a paginated Graph API response.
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

      if (response['@odata.nextLink']) {
        nextUrl = response['@odata.nextLink'];
      } else {
        break;
      }
    }

    return allValues;
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
