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
 *   - Mail.Send is requested for direct sending from own account
 *   - Mail.Send.Shared is also requested for delegate send-on-behalf-of
 *   - offline_access gives us refresh tokens for long-lived sessions
 *   - *.Shared scopes enable delegate access (--as flag)
 *
 * SAFETY: The send command still prompts for confirmation before sending.
 * The permissions system (permissions.js) can restrict Mail.Send per-account.
 */
import * as msal from '@azure/msal-node';
import { createCachePlugin } from './token-cache.js';

/**
 * Scopes requested during authentication.
 *
 * Scopes are requested at login time and cannot be changed without re-authenticating.
 * If you add scopes here, users must `auth logout` then `auth login` again.
 */
const SCOPES = [
  'User.Read',           // Read user profile (needed for auth status display)
  'Mail.Read',           // Read own mail
  'Mail.ReadWrite',      // Create drafts, move, flag, mark-read in own mailbox
  'Mail.Send',           // Send mail from own account
  'Mail.Read.Shared',    // Read delegate mailboxes (--as flag)
  'Mail.ReadWrite.Shared', // Create drafts in delegate mailboxes
  'Mail.Send.Shared',    // Send on behalf of delegate
  'Calendars.Read',      // Read own calendar
  'Calendars.ReadWrite', // Create events in own calendar
  'Calendars.Read.Shared', // Read delegate calendars
  'offline_access',      // Gives us a refresh token for long-lived sessions
];

/**
 * OneDrive scopes — opt-in only.
 *
 * These must be added to the Azure App Registration's API permissions
 * before they can be requested. Including them in the default list breaks
 * existing users whose App Registration doesn't have Files permissions.
 *
 * To enable: add Files.Read (or Files.ReadWrite) in Azure Portal →
 * App Registrations → API permissions, then re-login.
 *
 * Users can also add them per-account:
 *   outlook-cli account add myacct --scopes "User.Read,Mail.Read,...,Files.Read,Files.ReadWrite,offline_access"
 */
export const DRIVE_SCOPES = ['Files.Read', 'Files.ReadWrite'];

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
 * Read-only scopes preset — only read permissions, no write/send capabilities.
 * Used when an account is configured with mode: "read-only".
 */
const READ_ONLY_SCOPES = [
  'User.Read',
  'Mail.Read',
  'Mail.Read.Shared',
  'Calendars.Read',
  'Calendars.Read.Shared',
  'Contacts.Read',
  'offline_access',
];

/**
 * Get the scopes for Graph API access.
 *
 * @param {object} [options] - Options for scope selection
 * @param {string[]} [options.customScopes] - Per-account custom scopes (overrides defaults)
 * @param {string} [options.mode] - Account mode: "read-only" uses read-only preset
 * @returns {string[]} Copy of the applicable scopes array
 */
export function getScopes(options = {}) {
  if (options.customScopes && options.customScopes.length > 0) {
    return [...options.customScopes];
  }
  if (options.mode === 'read-only') {
    return [...READ_ONLY_SCOPES];
  }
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
 * @param {object} msalClient - MSAL PublicClientApplication instance
 * @param {object} [options] - Options for scope selection
 * @param {string[]} [options.customScopes] - Per-account custom scopes
 * @param {string} [options.mode] - Account mode ("read-only" uses read-only preset)
 *
 * Returns { result, reason } where:
 *   - result is the AuthenticationResult or null
 *   - reason explains why result is null (for user-facing diagnostics)
 *
 * Throws network errors so callers can distinguish "network down" from "token expired".
 */
export async function acquireTokenSilently(msalClient, options = {}) {
  const scopes = getScopes(options);
  const cache = msalClient.getTokenCache();
  const accounts = await cache.getAllAccounts();

  if (accounts.length === 0) {
    return { result: null, reason: 'no_account' };
  }

  try {
    // accounts[0] — we store one account per PCA instance (one per alias).
    // Multi-account is handled by having separate PCA instances, not multiple
    // accounts in a single PCA.
    const result = await msalClient.acquireTokenSilent({
      account: accounts[0],
      scopes,
    });
    return { result, reason: null };
  } catch (err) {
    // Only return null for known "reauth required" cases.
    // Network errors and unexpected failures must bubble up so the caller
    // can show the real cause instead of misleading "token expired" messages.
    const msg = err?.message || '';
    const errorCode = err?.errorCode || '';

    // MSAL InteractionRequiredAuthError — user must re-login.
    // Common cause: new scopes added to the scope list after a code update.
    // The cached token doesn't have the new scopes, so MSAL can't refresh silently.
    if (err?.name === 'InteractionRequiredAuthError') {
      const isConsentRequired = errorCode === 'consent_required'
        || msg.includes('consent_required')
        || msg.includes('AADSTS65001');
      return {
        result: null,
        reason: isConsentRequired ? 'consent_required' : 'interaction_required',
      };
    }

    // invalid_grant — could be refresh token expired/revoked, password changed,
    // unauthorized scopes, or abuse detection (too many auth attempts).
    // Many AADSTS errors arrive as invalid_grant, so check specific codes first.
    if (errorCode === 'invalid_grant' || msg.includes('invalid_grant')) {
      // MFA required (AADSTS50076, AADSTS50079)
      if (msg.includes('AADSTS50076') || msg.includes('AADSTS50079')) {
        return { result: null, reason: 'mfa_required' };
      }
      // Password changed (AADSTS50173)
      if (msg.includes('AADSTS50173')) {
        return { result: null, reason: 'password_changed' };
      }
      // Refresh token fully expired (AADSTS70043, AADSTS700082)
      if (msg.includes('AADSTS70043') || msg.includes('AADSTS700082')) {
        return { result: null, reason: 'refresh_token_expired' };
      }
      // AADSTS70000 has multiple sub-causes — check message text to differentiate
      if (msg.includes('AADSTS70000')) {
        if (msg.includes('unauthorized')) {
          return { result: null, reason: 'scopes_unauthorized' };
        }
        if (msg.includes('abuse')) {
          return { result: null, reason: 'rate_limited' };
        }
      }
      // Generic invalid_grant without a specific AADSTS code
      return { result: null, reason: 'refresh_token_expired' };
    }

    // AADSTS errors with non-invalid_grant error codes (uncommon but possible)
    if (msg.includes('AADSTS50076') || msg.includes('AADSTS50079')) {
      return { result: null, reason: 'mfa_required' };
    }
    if (msg.includes('AADSTS50173')) {
      return { result: null, reason: 'password_changed' };
    }

    // Everything else (network errors, unexpected MSAL failures) — let it throw
    throw err;
  }
}
