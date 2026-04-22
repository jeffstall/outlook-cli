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

  // ── ServerError: invalid_grant with AADSTS70000 subtypes ──────────────────
  // These tests cover the invalid_grant error code, which Azure AD overloads
  // for multiple failure reasons. The AADSTS sub-code in the message body is
  // the only way to distinguish them. Misclassifying any of these means the
  // user gets the wrong remediation advice (e.g., "re-login" when the real
  // fix is "wait 10 minutes" or "update app registration").

  // WHY: Verifies that scope-rejection errors are not misclassified as
  // refresh_token_expired (the generic invalid_grant fallback). If this
  // fails, users whose app registration is missing a scope will be told
  // to re-login — which will fail again for the same reason.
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

  // WHY: Abuse-mode errors share the same AADSTS70000 code as
  // scopes_unauthorized. If the message-body match is too broad or too
  // narrow, rate-limited users get told to fix their scopes (wrong) or
  // scope-rejected users get told to wait (also wrong). Both are
  // time-wasting dead ends.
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

  // WHY: This is the fallback for invalid_grant when no AADSTS sub-code
  // matches. It must only fire after the more-specific AADSTS70000 and
  // AADSTS50xxx checks. If this catches too eagerly, scopes_unauthorized
  // and rate_limited errors silently become "token expired" — and the
  // user re-authenticates into the exact same error.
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

  // ── InteractionRequiredAuthError subtypes ─────────────────────────────────
  // MSAL throws InteractionRequiredAuthError when silent token acquisition
  // cannot succeed and the user must take action in a browser. The errorCode
  // field distinguishes consent vs. generic interaction cases.

  // WHY: consent_required maps to a specific user action: re-run
  // `outlook-cli auth login` to grant new scopes. If misclassified as
  // generic interaction_required, client.js shows a vague "re-authenticate"
  // message instead of telling the user exactly which scopes need consent.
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

  // WHY: This is the catch-all for InteractionRequiredAuthError when the
  // errorCode is not consent_required. If this test fails, unknown
  // interaction errors may throw as unhandled exceptions instead of
  // returning a classifiable reason — crashing the CLI instead of
  // showing a helpful "please re-authenticate" message.
  it('should return interaction_required for generic InteractionRequired errors', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeInteractionRequiredError('interaction_required', 'User interaction is required')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('interaction_required');
  });

  // ── AADSTS 50xxx: account-level policy errors ────────────────────────────
  // These are ServerErrors with invalid_grant but carry AADSTS50xxx codes
  // that indicate tenant or account policy changes (MFA enforcement,
  // password resets). They must be matched before the generic
  // refresh_token_expired fallback.

  // WHY: MFA enforcement is an admin action the user cannot fix by
  // re-logging in from the CLI. If misclassified as refresh_token_expired,
  // the user enters a re-login loop that never succeeds because the
  // device code flow also requires MFA. The correct message tells them
  // to complete MFA in a browser first.
  it('should return mfa_required for AADSTS50076', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError('invalid_grant', 'AADSTS50076: Due to a configuration change, MFA is required')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('mfa_required');
  });

  // WHY: Password changes invalidate all refresh tokens. If this is
  // misclassified as generic refresh_token_expired, the error message
  // omits the critical detail that the password was changed — which
  // matters for security-conscious users who need to know whether
  // their token expired naturally or was revoked by a credential reset.
  it('should return password_changed for AADSTS50173', async () => {
    mockPca.acquireTokenSilent.mockRejectedValueOnce(
      makeServerError('invalid_grant', 'AADSTS50173: The provided grant has expired due to password change')
    );

    const result = await acquireTokenSilently(mockPca, {});
    expect(result.result).toBeNull();
    expect(result.reason).toBe('password_changed');
  });

  // ── Edge cases: no account, network failure, and success ─────────────────

  // WHY: An empty token cache is a distinct state from an auth error —
  // the user has never logged in (or cache was cleared). If this returns
  // refresh_token_expired instead of no_account, the error message says
  // "your session expired" to a user who never had a session, which is
  // confusing and suggests a bug rather than a first-run setup step.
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

  // WHY: Network errors (DNS failure, timeout) must propagate as
  // exceptions so client.js's network-error handler can apply retry
  // logic with backoff. If acquireTokenSilently swallows them into a
  // { result: null, reason } tuple, the caller skips retry and shows
  // a misleading auth-error message instead of "no network".
  it('should throw network errors instead of classifying them', async () => {
    const networkErr = new Error('getaddrinfo ENOTFOUND login.microsoftonline.com');
    networkErr.code = 'ENOTFOUND';

    mockPca.acquireTokenSilent.mockRejectedValueOnce(networkErr);

    await expect(acquireTokenSilently(mockPca, {})).rejects.toThrow('ENOTFOUND');
  });

  // WHY: The happy path must return { result: token, reason: null }.
  // If reason is non-null on success, client.js treats a valid token
  // as an error and forces re-authentication — breaking every single
  // API call for every user.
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
