/**
 * MSAL (Microsoft Authentication Library) client factory and token management.
 *
 * Architecture overview:
 *   1. Each CLI account gets its own MSAL PublicClientApplication (PCA)
 *   2. The PCA handles token lifecycle: acquire, refresh, cache
 *   3. Tokens are persisted via an encrypted cache plugin (token-cache.js)
 *   4. Silent acquisition is tried first; interactive/device-code flows are fallbacks
 *
 * Why PublicClientApplication (not ConfidentialClient)?
 *   - CLI apps are "public clients" — they run on the user's machine and can't keep
 *     a client secret safe. MSAL enforces PKCE for public clients automatically.
 *   - No client secret means the App Registration is safe to share across users.
 *
 * Scope design decisions:
 *   - Mail.Send is intentionally NEVER requested (hard security boundary)
 *   - Mail.Send.Shared IS requested — it's a completely separate permission that only
 *     allows sending on behalf of users who've explicitly granted delegate access
 *   - offline_access gives us refresh tokens for long-lived sessions
 *   - *.Shared scopes enable delegate access (--as flag)
 */
import * as msal from '@azure/msal-node';
import { createCachePlugin } from './token-cache.js';

/**
 * Scopes requested during authentication.
 *
 * CRITICAL: Mail.Send must NEVER appear here. The token-validator.js module
 * provides defense-in-depth by rejecting tokens that contain Mail.Send.
 *
 * Scopes are requested at login time and cannot be changed without re-authenticating.
 * If you add scopes here, users must `auth logout` then `auth login` again.
 */
const SCOPES = [
  'User.Read',           // Read user profile (needed for auth status display)
  'Mail.Read',           // Read own mail
  'Mail.ReadWrite',      // Create drafts, move, flag, mark-read in own mailbox
  'Mail.Read.Shared',    // Read delegate mailboxes (--as flag)
  'Mail.ReadWrite.Shared', // Create drafts in delegate mailboxes
  'Mail.Send.Shared',    // Send on behalf of delegate (NOT the same as Mail.Send)
  'Calendars.Read',      // Read own calendar
  'Calendars.ReadWrite', // Create events in own calendar
  'Calendars.Read.Shared', // Read delegate calendars
  'offline_access',      // Gives us a refresh token for long-lived sessions
];

// Redirect port for interactive (PKCE) auth flow.
// Chosen to avoid conflicts with common dev servers (3000, 8080, etc.).
const REDIRECT_PORT = 53847;
const REDIRECT_URI = `http://localhost:${REDIRECT_PORT}/callback`;

/**
 * Create an MSAL PublicClientApplication for a specific account.
 *
 * @param {string} accountAlias - Account nickname (e.g., "personal", "work")
 * @param {string} clientId - Azure App Registration Application (client) ID
 * @param {string} tenantId - Azure tenant ID. Defaults to "common" which supports
 *   both personal and organizational accounts. Auto-corrected to "consumers" or
 *   "organizations" by auth-flows.js if needed.
 */
export async function createMsalClient(accountAlias, clientId, tenantId = 'common') {
  // Each account gets its own encrypted cache file (~/.outlook-cli/cache-<alias>.enc)
  const cachePlugin = createCachePlugin(accountAlias);

  const config = {
    auth: {
      clientId,
      // Authority determines which account types can authenticate.
      // /common = personal + work/school, /consumers = personal only,
      // /organizations = work/school only, /{tenant-id} = specific tenant
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: {
      // MSAL calls beforeCacheAccess (decrypt from disk) and afterCacheAccess
      // (encrypt to disk) around every token operation
      cachePlugin,
    },
    system: {
      loggerOptions: {
        logLevel: msal.LogLevel.Warning,
      },
    },
  };

  const pca = new msal.PublicClientApplication(config);
  return pca;
}

/**
 * Get the standard scopes for Graph API access.
 * Returns a copy to prevent callers from modifying the canonical list.
 */
export function getScopes() {
  return [...SCOPES];
}

/**
 * Get the redirect URI for interactive auth.
 */
export function getRedirectUri() {
  return REDIRECT_URI;
}

/**
 * Get the redirect port.
 */
export function getRedirectPort() {
  return REDIRECT_PORT;
}

/**
 * Attempt silent token acquisition using the cached refresh token.
 *
 * This is the primary token acquisition path — called before every Graph API request.
 * MSAL handles refresh token rotation automatically:
 *   1. If access token is still valid → returns it immediately (cached in memory)
 *   2. If access token expired but refresh token is valid → exchanges for new tokens
 *   3. If both expired → returns null (caller must initiate interactive login)
 *
 * Returns null if no cached account exists or silent acquisition fails.
 */
export async function acquireTokenSilently(msalClient) {
  const cache = msalClient.getTokenCache();
  const accounts = await cache.getAllAccounts();

  if (accounts.length === 0) {
    return null;
  }

  try {
    // accounts[0] — we store one account per PCA instance (one per alias).
    // Multi-account is handled by having separate PCA instances, not multiple
    // accounts in a single PCA.
    const result = await msalClient.acquireTokenSilent({
      account: accounts[0],
      scopes: SCOPES,
    });
    return result;
  } catch {
    // Silent acquisition can fail if refresh token is revoked, expired,
    // or the user's password changed. Caller should prompt for re-login.
    return null;
  }
}
