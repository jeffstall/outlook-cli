/**
 * Tests for MSAL error classification in acquireTokenSilently.
 *
 * These tests verify that different Azure AD error responses are correctly
 * mapped to specific reason codes, which drive the user-facing error
 * messages in client.js. Getting this classification wrong means users
 * see misleading errors (e.g., "token expired" when the real issue is
 * unauthorized scopes or rate limiting).
 *
 * Each test creates a mock MSAL PublicClientApplication that throws a
 * specific error type, then verifies acquireTokenSilently returns the
 * correct { result, reason } tuple.
 */
import { describe, it, expect, vi, beforeEach } from 'vitest';

// Mock the MSAL module and crypto to avoid real file I/O
vi.mock('@azure/msal-node', () => ({
  PublicClientApplication: vi.fn(),
  LogLevel: { Error: 0, Warning: 1, Info: 2, Debug: 3, Trace: 4, Verbose: 5 },
  CryptoProvider: vi.fn(() => ({ createNewGuid: () => 'mock-guid' })),
}));

vi.mock('../../../src/node/security/crypto.js', () => ({
  encrypt: vi.fn(),
  decrypt: vi.fn(() => JSON.stringify({ Account: {}, RefreshToken: {} })),
}));

vi.mock('../../../src/node/auth/token-cache.js', () => ({
  createCachePlugin: vi.fn(() => ({
    beforeCacheAccess: vi.fn(),
    afterCacheAccess: vi.fn(),
  })),
}));

// Create mock MSAL errors that mirror real Azure AD responses
function makeServerError(errorCode, message) {
  const err = new Error(message);
  err.name = 'ServerError';
  err.errorCode = errorCode;
  return err;
}

function makeInteractionRequiredError(errorCode, message) {
  const err = new Error(message);
  err.name = 'InteractionRequiredAuthError';
  err.errorCode = errorCode;
  return err;
}

describe('MSAL error classification', () => {
  let acquireTokenSilently;
  let mockPca;

  beforeEach(async () => {
    vi.resetModules();

    // Create a mock PCA with one cached account
    mockPca = {
      getTokenCache: () => ({
        getAllAccounts: () => [{ username: 'test@outlook.com', homeAccountId: 'home-id' }],
      }),
      acquireTokenSilent: vi.fn(),
    };

    const mod = await import('../../../src/node/auth/msal-client.js');
    acquireTokenSilently = mod.acquireTokenSilently;
  });

  it('should return scopes_unauthorized when Azure rejects unauthorized scopes', async () => {
    // This error occurs when the Azure App Registration doesn't have
    // all the scopes that the CLI requests. E.g., requesting Files.Read
    // when the app only has Mail.Read configured.
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError(
        'invalid_grant',
        'invalid_grant: Error(s): 70000 - AADSTS70000: The request was denied because one or more scopes requested are unauthorized or expired.'
      )
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('scopes_unauthorized');
  });

  it('should return rate_limited when Azure detects abuse', async () => {
    // This error occurs when too many auth attempts trigger Microsoft's
    // abuse protection. The user must wait 5-10 minutes.
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError(
        'invalid_grant',
        'invalid_grant: Error(s): 70000 - AADSTS70000: User account is found to be in service abuse mode.'
      )
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('rate_limited');
  });

  it('should return refresh_token_expired for generic invalid_grant', async () => {
    // Generic invalid_grant without AADSTS70000 details means the
    // refresh token has expired or been revoked.
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError('invalid_grant', 'invalid_grant: token has been revoked')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('refresh_token_expired');
  });

  it('should return consent_required for InteractionRequiredAuthError with consent', async () => {
    // This occurs when new scopes need user consent (e.g., after a CLI
    // update adds new features). MSAL can't silently get a new token.
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeInteractionRequiredError('consent_required', 'AADSTS65001: consent is required')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('consent_required');
  });

  it('should return interaction_required for generic InteractionRequired errors', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeInteractionRequiredError('interaction_required', 'User interaction is required')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('interaction_required');
  });

  it('should return mfa_required for AADSTS50076', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError('invalid_grant', 'AADSTS50076: Due to a configuration change, MFA is required')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('mfa_required');
  });

  it('should return password_changed for AADSTS50173', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError('invalid_grant', 'AADSTS50173: The provided grant has expired due to password change')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('password_changed');
  });

  it('should return no_account when cache has no accounts', async () => {
    const emptyPca = {
      getTokenCache: () => ({
        getAllAccounts: () => [],
      }),
    };

    const result = await acquireTokenSilently(emptyPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('no_account');
  });

  it('should throw network errors instead of classifying them', async () => {
    const networkErr = new Error('getaddrinfo ENOTFOUND login.microsoftonline.com');
    networkErr.code = 'ENOTFOUND';

    mockPca.acquireTokenSilent.mockRejectedValueOnce(networkErr);

    await expect(acquireTokenSilently(mockPca, {})).rejects.toThrow('ENOTFOUND');
  });

  it('should return success when token acquisition works', async () => {
    const mockToken = {
      accessToken: 'eyJ0eXAiOiJKV1...',
      scopes: ['User.Read', 'Mail.Read'],
      expiresOn: new Date(Date.now() + 3600_000),
    };
    mockPca.acquireTokenSilent.mockResolvedValueOnce(mockToken);

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBe(mockToken);
    expect(result.reason).toBeNull();
  });
});
