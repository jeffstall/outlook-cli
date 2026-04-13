import * as msal from '@azure/msal-node';
import { createCachePlugin } from './token-cache.js';

const SCOPES = [
  'User.Read',
  'Mail.Read',
  'Mail.ReadWrite',
  'Mail.Read.Shared',
  'Mail.ReadWrite.Shared',
  'Mail.Send.Shared',
  'Calendars.Read',
  'Calendars.ReadWrite',
  'Calendars.Read.Shared',
  'offline_access',
];

// Redirect port for interactive auth
const REDIRECT_PORT = 53847;
const REDIRECT_URI = `http://localhost:${REDIRECT_PORT}/callback`;

/**
 * Create an MSAL PublicClientApplication for an account.
 */
export async function createMsalClient(accountAlias, clientId, tenantId = 'common') {
  const cachePlugin = createCachePlugin(accountAlias);

  const config = {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: {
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
 * Attempt silent token acquisition (using cached refresh token).
 * Returns null if no cached account or silent acquisition fails.
 */
export async function acquireTokenSilently(msalClient) {
  const cache = msalClient.getTokenCache();
  const accounts = await cache.getAllAccounts();

  if (accounts.length === 0) {
    return null;
  }

  try {
    const result = await msalClient.acquireTokenSilent({
      account: accounts[0],
      scopes: SCOPES,
    });
    return result;
  } catch {
    return null;
  }
}
