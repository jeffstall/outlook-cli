/**
 * Tests for src/node/security/token-validator.js — Defense-in-Depth Token Scope Validator
 *
 * This module prevents the application from ever using a token with Mail.Send
 * permission, even if the Azure App Registration is misconfigured. It acts as
 * a last line of defense before any Graph API call.
 *
 * These tests verify:
 * - JWT payload decoding (3-part base64url format)
 * - Graceful handling of opaque (non-JWT) tokens from personal Microsoft accounts
 * - Forbidden scope detection (Mail.Send, Mail.ReadWrite.All)
 * - Allowed scopes that sound dangerous but are safe (Mail.Send.Shared)
 * - MSAL result validation (both scopes array and embedded JWT)
 * - Custom forbidden scope lists
 * - Edge cases: missing scp claim, empty scp, non-string input
 *
 * Related: src/node/graph/client.js (calls validateTokenScopes on every token)
 *          src/node/auth/msal-client.js (acquires tokens with safe scope list)
 */
import { describe, it, expect } from 'vitest';
import { decodeJwtPayload, checkScopes, validateTokenScopes } from '../../../src/node/security/token-validator.js';

/**
 * Helper: create a fake JWT with given payload.
 * Produces a 3-part base64url token with a fake signature.
 * Used to test JWT decoding without real cryptographic signing.
 */
function createFakeJwt(payload) {
  const header = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT' })).toString('base64url');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const signature = 'fake-signature';
  return `${header}.${body}.${signature}`;
}

describe('JWT Payload Decoder', () => {
  it('should decode a valid JWT payload', () => {
    const token = createFakeJwt({ sub: '123', name: 'Test User', scp: 'Mail.Read User.Read' });
    const payload = decodeJwtPayload(token);
    expect(payload.sub).toBe('123');
    expect(payload.name).toBe('Test User');
    expect(payload.scp).toBe('Mail.Read User.Read');
  });

  it('should return null for non-string input', () => {
    expect(decodeJwtPayload(null)).toBeNull();
    expect(decodeJwtPayload(undefined)).toBeNull();
    expect(decodeJwtPayload(123)).toBeNull();
  });

  it('should return null for empty string', () => {
    expect(decodeJwtPayload('')).toBeNull();
  });

  it('should return null for opaque tokens (non-JWT format)', () => {
    expect(decodeJwtPayload('only.two')).toBeNull();
    expect(decodeJwtPayload('no-dots')).toBeNull();
    expect(decodeJwtPayload('opaque-access-token-from-microsoft')).toBeNull();
  });
});

describe('Scope Checker', () => {
  it('should pass token with only safe scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.ReadWrite Calendars.Read User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
    expect(result.scopes).toContain('Mail.Read');
  });

  it('should reject token with Mail.Send', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.Send');
  });

  it('should allow token with Mail.Send.Shared (delegate send)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send.Shared' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should reject token with Mail.ReadWrite.All', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.ReadWrite.All');
  });

  it('should detect multiple forbidden scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Send Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toHaveLength(2);
  });

  it('should handle empty scp claim', () => {
    const token = createFakeJwt({ scp: '' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should handle missing scp claim', () => {
    const token = createFakeJwt({ sub: '123' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should pass opaque (non-JWT) tokens', () => {
    const result = checkScopes('opaque-access-token');
    expect(result.valid).toBe(true);
    expect(result.opaque).toBe(true);
  });
});

describe('validateTokenScopes', () => {
  it('should not throw for safe JWT tokens', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.Read' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  it('should throw for JWT tokens with Mail.Send', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    expect(() => validateTokenScopes(token)).toThrow('SECURITY');
    expect(() => validateTokenScopes(token)).toThrow('Mail.Send');
  });

  it('should not throw for opaque (non-JWT) tokens', () => {
    expect(() => validateTokenScopes('opaque-token')).not.toThrow();
  });

  it('should validate MSAL result objects with safe scopes', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  it('should throw for MSAL result objects with Mail.Send', () => {
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
    expect(() => validateTokenScopes(result)).toThrow('Mail.Send');
  });

  it('should check both scopes array and JWT in MSAL result', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    const result = { scopes: ['Mail.Read'], accessToken: token };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
  });

  // Verify Mail.Send in scp claim is rejected by default (core security invariant)
  it('should reject JWT token with Mail.Send in scp claim via validateTokenScopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    expect(() => validateTokenScopes(token)).toThrow('SECURITY');
    expect(() => validateTokenScopes(token)).toThrow('Mail.Send');
  });

  // Verify custom forbidden list overrides the defaults
  it('should respect a custom forbidden scopes list', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.ReadWrite' });
    // Custom list forbids Calendars.ReadWrite
    expect(() => validateTokenScopes(token, ['Calendars.ReadWrite'])).toThrow('SECURITY');
    expect(() => validateTokenScopes(token, ['Calendars.ReadWrite'])).toThrow('Calendars.ReadWrite');

    // Same token should pass with default forbidden list
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // Non-JWT opaque tokens must be handled gracefully — personal Microsoft
  // accounts return opaque tokens that can't be decoded
  it('should handle non-JWT opaque token gracefully in validateTokenScopes', () => {
    expect(() => validateTokenScopes('opaque-access-token-string')).not.toThrow();
    expect(() => validateTokenScopes('EwBIA...')).not.toThrow();
    expect(() => validateTokenScopes('a.b')).not.toThrow();
  });

  // Token with no scp claim should be treated as having no dangerous scopes
  it('should pass JWT token with no scp claim', () => {
    const token = createFakeJwt({ sub: 'user-123', aud: 'https://graph.microsoft.com' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // Verify case-insensitive scope matching (Microsoft may return mixed case)
  it('should detect forbidden scopes case-insensitively', () => {
    const token = createFakeJwt({ scp: 'mail.send Mail.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('mail.send');
  });

  // MSAL result with no accessToken — only scopes array is checked
  it('should validate MSAL result with no accessToken field', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'] };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  // MSAL result with Mail.Send in scopes array but not in JWT
  it('should reject MSAL result when scopes array contains Mail.Send even if JWT is clean', () => {
    const cleanToken = createFakeJwt({ scp: 'Mail.Read' });
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: cleanToken };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
  });
});
